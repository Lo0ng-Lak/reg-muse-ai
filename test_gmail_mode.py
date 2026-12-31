"""Regression and integration tests for the isolated Gmail + Master Mailbox mode.

Covers:
- Master Gmail IMAP matching across forwarding headers (To, Delivered-To,
  X-Forwarded-For, X-Original-To, Received) and forwarded body text.
- Multi-lane OTP isolation inside a single shared master mailbox.
- Spam folder fallback and skipping Google forwarding confirmation emails.
- Isolated Gmail mode storage (parsing, .txt/.xlsx import, Excel export,
  used-status skip, isolated invite chain).
- Coordinator multi-lane Gmail queue execution without touching legacy
  accounts.db or meta_accounts.xlsx, and without writing App Password to disk.
- Desktop UI GmailTab smoke test (when a display is available).
"""

from email.message import EmailMessage
import json
from pathlib import Path
import queue
import sys
import tempfile
import threading
import time
import types

SRC = Path(__file__).resolve().parent / "src"
sys.path.insert(0, str(SRC))

# Stub keyring before importing storage/gmail_mode_store so tests never touch
# the real Windows Credential Manager.
_keyring_store = {}
_fake_keyring = types.ModuleType("keyring")
_fake_keyring.get_password = lambda s, u: _keyring_store.get((s, u))
_fake_keyring.set_password = lambda s, u, p: _keyring_store.__setitem__((s, u), p)
_fake_keyring.delete_password = lambda s, u: _keyring_store.pop((s, u), None)
sys.modules["keyring"] = _fake_keyring

import paths  # noqa: E402

TMP = Path(tempfile.mkdtemp(prefix="muse-gmail-mode-test-"))
paths.data_file = lambda name: TMP / name

import storage  # noqa: E402

storage.SPREADSHEET_FILE = TMP / "accounts.xlsx"
storage.PENDING_SPREADSHEET_FILE = TMP / "accounts.pending.xlsx"
storage.ACCOUNTS_DB_FILE = TMP / "accounts.db"
storage.META_SPREADSHEET_FILE = TMP / "meta_accounts.xlsx"
storage.META_PENDING_SPREADSHEET_FILE = TMP / "meta_accounts.pending.xlsx"

import gmail_imap  # noqa: E402
import gmail_mode_store  # noqa: E402
import mail_providers  # noqa: E402
from coordinator import Coordinator, RunSettings  # noqa: E402

gmail_mode_store.DEFAULT_OUTPUT_EXCEL = TMP / "gmail_accounts.xlsx"


def _make_email_bytes(
    *,
    subject,
    body_text="",
    body_html="",
    from_addr="security@mail.meta.com",
    to_addr="master@gmail.com",
    extra_headers=None,
):
    msg = EmailMessage()
    msg["From"] = from_addr
    msg["To"] = to_addr
    msg["Subject"] = subject
    for key, value in (extra_headers or []):
        msg[key] = value
    if body_html and body_text:
        msg.set_content(body_text)
        msg.add_alternative(body_html, subtype="html")
    elif body_html:
        msg.set_content(body_html, subtype="html")
    else:
        msg.set_content(body_text)
    return msg.as_bytes()


class _FakeIMAPClient:
    """In-memory IMAP4_SSL stub supporting SELECT and UID SEARCH/FETCH."""

    def __init__(self, folders):
        self.folders = folders  # {folder_name: [(uid_str, raw_bytes), ...]}
        self.current_folder = None
        self.logged_out = False

    def select(self, folder, readonly=True):
        key = folder.strip('"')
        if key not in self.folders:
            return "NO", [b"Folder not found"]
        self.current_folder = key
        return "OK", [str(len(self.folders[key])).encode("ascii")]

    def uid(self, command, *args):
        items = self.folders.get(self.current_folder, [])
        cmd = command.upper()
        if cmd == "SEARCH":
            uids = " ".join(uid for uid, _ in items).encode("ascii")
            return "OK", [uids]
        if cmd == "FETCH":
            uid_set = set(str(args[0]).split(","))
            query = str(args[1]).upper()
            result = []
            for uid, raw in items:
                if uid not in uid_set:
                    continue
                if "BODY.PEEK[HEADER]" in query:
                    header_bytes = raw.split(b"\r\n\r\n", 1)[0]
                    if header_bytes == raw:
                        header_bytes = raw.split(b"\n\n", 1)[0]
                    meta = f"1 (UID {uid} RFC822.SIZE {len(raw)} BODY[HEADER] {{{len(header_bytes)}}})".encode("ascii")
                    result.append((meta, header_bytes))
                else:
                    meta = f"1 (UID {uid} BODY[] {{{len(raw)}}})".encode("ascii")
                    result.append((meta, raw))
            return "OK", result
        return "NO", []

    def logout(self):
        self.logged_out = True
        return "BYE", [b"Logged out"]


def test_imap_header_body_spam_and_multilane_isolation():
    """Messages in the shared master mailbox match only their intended sub-Gmail."""
    gmail_imap.clear_cache()
    msg_lane1 = _make_email_bytes(
        subject="Your Muse verification code",
        body_text="Enter code 111222 to verify.",
        to_addr="sub1@gmail.com",
        extra_headers=[
            ("Delivered-To", "master@gmail.com"),
            ("X-Forwarded-For", "sub1@gmail.com master@gmail.com"),
        ],
    )
    msg_lane2_body_only = _make_email_bytes(
        subject="Fwd: Confirm your account",
        body_text="---------- Forwarded message ---------\nTo: sub2@gmail.com\nYour code is 333444.",
        to_addr="master@gmail.com",
    )
    msg_forward_confirm = _make_email_bytes(
        subject="Gmail Forwarding Confirmation - Receive Mail from sub1@gmail.com",
        body_text="Confirmation code: 999888 for sub1@gmail.com",
        from_addr="forwarding-noreply@google.com",
        to_addr="master@gmail.com",
    )
    msg_spam_lane3 = _make_email_bytes(
        subject="Security code for Muse",
        body_html="<p>Code for sub3@gmail.com: <b>555666</b></p>",
        to_addr="master@gmail.com",
        extra_headers=[("X-Original-To", "sub3@gmail.com")],
    )
    folders = {
        "INBOX": [
            ("10", msg_forward_confirm),
            ("11", msg_lane1),
            ("12", msg_lane2_body_only),
        ],
        "[Gmail]/Spam": [
            ("50", msg_spam_lane3),
        ],
    }

    orig_open = gmail_imap._open_imap
    try:
        gmail_imap._open_imap = lambda *_a, **_kw: _FakeIMAPClient(folders)

        # Lane 1 sees ONLY msg 11 (skips Google forwarding confirm 10 and lane 2's 12)
        mb1 = {
            "provider": "gmail_imap",
            "email": "sub1@gmail.com",
            "secret": "abcd efgh ijkl mnop",
            "master_email": "master@gmail.com",
        }
        list1 = mail_providers.list_messages(mb1)
        assert [m["id"] for m in list1] == ["INBOX:11"], list1
        body1 = mail_providers.read_message(mb1, "INBOX:11")
        assert "111222" in body1, body1

        # Lane 2 matches via forwarded body text ONLY (msg 12)
        mb2 = {
            "provider": "gmail_imap",
            "email": "sub2@gmail.com",
            "secret": "abcd efgh ijkl mnop",
            "master_email": "master@gmail.com",
        }
        list2 = mail_providers.list_messages(mb2)
        assert [m["id"] for m in list2] == ["INBOX:12"], list2
        body2 = mail_providers.read_message(mb2, "INBOX:12")
        assert "333444" in body2, body2

        # Lane 3 matches inside [Gmail]/Spam via X-Original-To + HTML body
        mb3 = {
            "provider": "gmail_imap",
            "email": "sub3@gmail.com",
            "secret": "abcd efgh ijkl mnop",
            "master_email": "master@gmail.com",
        }
        list3 = mail_providers.list_messages(mb3)
        assert [m["id"] for m in list3] == ["SPAM:50"], list3
        body3 = mail_providers.read_message(mb3, "SPAM:50")
        assert "555666" in body3, body3

        # Legacy temp-mail dropdown PROVIDERS must remain unchanged
        provider_ids = [pid for pid, _ in mail_providers.PROVIDERS]
        assert "gmail_imap" not in provider_ids, provider_ids
    finally:
        gmail_imap._open_imap = orig_open
        gmail_imap.clear_cache()


def test_gmail_mode_store_parsing_import_excel_and_skip():
    """Store parses pasted text, imports txt/xlsx, writes separate Excel, and skips done emails."""
    parsed = gmail_mode_store.parse_gmail_lines(
        "\n".join(
            [
                "# comment line",
                "user1@gmail.com",
                "USER1@gmail.com",  # duplicate
                "user2@gmail.com|somepassword|extra",
                "not-an-email",
                "  user3@gmail.com:pass  ",
            ]
        )
    )
    assert parsed == ["user1@gmail.com", "user2@gmail.com", "user3@gmail.com"], parsed

    # Import from .txt
    txt_file = TMP / "gmails.txt"
    txt_file.write_text("alpha@gmail.com\nbeta@gmail.com|pw\n", encoding="utf-8")
    assert gmail_mode_store.import_gmails_from_file(txt_file) == [
        "alpha@gmail.com",
        "beta@gmail.com",
    ]

    # Import from .xlsx
    from openpyxl import Workbook, load_workbook

    xlsx_in = TMP / "gmails_in.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append(["STT", "Email"])
    ws.append([1, "gamma@gmail.com"])
    ws.append([2, "delta@gmail.com"])
    wb.save(xlsx_in)
    assert gmail_mode_store.import_gmails_from_file(xlsx_in) == [
        "gamma@gmail.com",
        "delta@gmail.com",
    ]

    # Config + keyring isolation
    gmail_mode_store.save_config(
        master_email="master.box@gmail.com",
        output_excel=str(TMP / "gmail_out.xlsx"),
    )
    gmail_mode_store.save_master_app_password("abcd efgh ijkl mnop")
    assert gmail_mode_store.load_master_app_password() == "abcdefghijklmnop"
    cfg_raw = (TMP / gmail_mode_store.GMAIL_CONFIG_FILE).read_text(encoding="utf-8")
    assert "abcdefghijklmnop" not in cfg_raw, "App password must never be written to config JSON"

    # Append output Excel and verify pending skips completed
    out_path = TMP / "gmail_out.xlsx"
    gmail_mode_store.append_gmail_account_row(
        out_path,
        "user1@gmail.com",
        master_email="master.box@gmail.com",
        cookie="hatch_sess=xyz",
        invite="INV111",
    )
    assert gmail_mode_store.pending_gmails(parsed, out_path) == [
        "user2@gmail.com",
        "user3@gmail.com",
    ]
    assert gmail_mode_store.last_invite_from_gmail_excel(out_path) == "INV111"

    wb_saved = load_workbook(out_path)
    rows = list(wb_saved.active.iter_rows(values_only=True))
    assert rows[0] == tuple(gmail_mode_store.GMAIL_EXCEL_HEADERS), rows[0]
    assert rows[1][1] == "user1@gmail.com"
    assert rows[1][2] == "master.box@gmail.com"
    assert rows[1][3] == "hatch_sess=xyz"
    assert rows[1][4] == "INV111"
    wb_saved.close()


def test_new_only_meta_email_classification():
    """Verify exact screenshot email formats: new account passes, login rejects, alerts ignored."""
    import browser_helper

    # Row 1 from screenshot: existing account login email
    assert (
        browser_helper._classify_meta_otp_email(
            "Use code 652543 to log in",
            "Hi harley, You can log into your Meta Account by entering the following code. "
            "Login code 652543 If you did not try to log in, you can disregard this message.",
        )
        == "existing_login"
    )
    # Row 2 from screenshot: new account confirmation email
    assert (
        browser_helper._classify_meta_otp_email(
            "Confirm your email for your new Meta account",
            "Please confirm your email for your new Meta account by entering the following "
            "confirmation code. Confirmation code 681618 If you did not request this...",
        )
        == "new_account"
    )
    # Row 3 from screenshot: unrelated payment alert must be ignored
    assert (
        browser_helper._classify_meta_otp_email(
            "Card payment failed due to transaction blocked",
            "Hi Test, Your payment of 123456 failed while attempting transaction.",
        )
        == "other"
    )

    # Test _verification_code_from_new_messages with new_account_only=True
    gmail_imap.clear_cache()
    msg_alert = _make_email_bytes(
        subject="Card payment failed due to transaction blocked",
        body_text="Transaction 999111 blocked for new1@gmail.com",
        to_addr="new1@gmail.com",
    )
    msg_new = _make_email_bytes(
        subject="Confirm your email for your new Meta account",
        body_text="Please confirm your email for your new Meta account by entering the "
        "following confirmation code. Confirmation code 681618",
        to_addr="new1@gmail.com",
    )
    msg_login = _make_email_bytes(
        subject="Use code 652543 to log in",
        body_text="Hi harley, You can log into your Meta Account by entering the "
        "following code. Login code 652543",
        to_addr="old1@gmail.com",
    )
    folders = {
        "INBOX": [
            ("1", msg_alert),
            ("2", msg_new),
            ("3", msg_login),
        ]
    }
    orig_open = gmail_imap._open_imap
    try:
        gmail_imap._open_imap = lambda *_a, **_kw: _FakeIMAPClient(folders)

        # Unrelated payment alert alone -> ignored (returns None)
        mb_new = {
            "provider": "gmail_imap",
            "email": "new1@gmail.com",
            "secret": "testapppassword",
            "master_email": "master@gmail.com",
        }
        assert (
            browser_helper._verification_code_from_new_messages(
                mb_new, {"INBOX:2"}, new_account_only=True
            )
            is None
        )
        # New account confirmation email -> extracts 681618
        code = browser_helper._verification_code_from_new_messages(
            mb_new, set(), new_account_only=True
        )
        assert code == "681618", code

        # Existing account login email -> raises _ExistingAccountError immediately
        mb_old = {
            "provider": "gmail_imap",
            "email": "old1@gmail.com",
            "secret": "testapppassword",
            "master_email": "master@gmail.com",
        }
        raised = False
        try:
            browser_helper._verification_code_from_new_messages(
                mb_old, set(), new_account_only=True
            )
        except browser_helper._ExistingAccountError as err:
            raised = True
            assert "EXISTING_ACCOUNT:" in str(err), err
        assert raised, "Expected _ExistingAccountError for login OTP email"
    finally:
        gmail_imap._open_imap = orig_open
        gmail_imap.clear_cache()


def test_coordinator_gmail_mode_multilane_and_isolation():
    """Coordinator runs Gmail mode: only newly created accounts pass/save, existing accounts skip, invite chains."""
    gmail_mode_store.reset_used_map()
    out_path = TMP / "coord_gmail_out.xlsx"
    if out_path.exists():
        out_path.unlink()

    coord = Coordinator()
    seen_lock = threading.Lock()
    seen_emails = []
    seen_mailboxes = []
    seen_redeems = {}

    def fake_run_helper(
        helper, address, index, total, meta=False, muse_login=False,
        card_id="", card_holder=None, vault=None, vault_lock=None, relogin=False,
        gmail_new_only=False,
    ):
        assert meta is False
        assert muse_login is False
        assert relogin is False
        assert gmail_new_only is True
        suffix = getattr(coord._lane_local, "suffix", "")
        mb_text = (TMP / f"mailbox{suffix}.txt").read_text(encoding="utf-8")
        mb_data = json.loads(mb_text)
        redeem_path = TMP / f"redeem{suffix}.txt"
        redeem_val = redeem_path.read_text(encoding="utf-8").strip() if redeem_path.exists() else ""
        with seen_lock:
            seen_emails.append(address)
            seen_mailboxes.append(mb_data)
            seen_redeems[address] = redeem_val
        # g2 = transient fail -> stays pending for retry
        if address == "g2@gmail.com":
            return False, False, False, False, "", "", False, False, "simulated timeout"
        # g3 = already has Meta account -> NOT saved, NOT pass, marked 'existing'
        if address == "g3@gmail.com":
            return (
                False,
                False,
                False,
                False,
                "",
                "",
                False,
                False,
                "EXISTING_ACCOUNT: Email đã có tài khoản Meta",
            )
        # g5 = OTP did not arrive after 2 minutes -> discarded, NOT saved, marked 'otp_timeout'
        if address == "g5@gmail.com":
            return (
                False,
                False,
                False,
                False,
                "",
                "",
                False,
                False,
                "OTP_TIMEOUT: Chờ quá 2 phút (120 giây) không thấy mã xác minh",
            )
        return True, False, False, False, f"hatch_sess={address}", f"CODE0{address[1]}", False, False, ""

    coord._run_helper = fake_run_helper
    all_emails = ["g1@gmail.com", "g2@gmail.com", "g3@gmail.com", "g4@gmail.com", "g5@gmail.com"]
    settings = RunSettings(
        total=0,
        pool=["127.0.0.1:8001:u1:p1"],
        per_proxy=5,
        lanes=1,
        direct=False,
        invite="SEED01",
        single_invite=False,
        bad_file=TMP / "bad-proxies-gmail.txt",
        bad_mapping={},
        gmail_mode=True,
        gmail_list=all_emails,
        gmail_master_email="master@gmail.com",
        gmail_output_path=str(out_path),
    )
    assert coord.start(settings) is True
    deadline = time.time() + 10
    while coord.running and time.time() < deadline:
        time.sleep(0.05)
    assert coord.running is False

    # Every Gmail processed once; invite chain advanced from SEED01 -> CODE01
    assert seen_emails == all_emails, seen_emails
    assert seen_redeems["g1@gmail.com"] == "SEED01", seen_redeems
    assert seen_redeems["g4@gmail.com"] == "CODE01", seen_redeems
    # Mailbox files use gmail_imap and never store plaintext App Password
    for mb in seen_mailboxes:
        assert mb["provider"] == "gmail_imap", mb
        assert mb["master_email"] == "master@gmail.com", mb
        assert mb["secret"] == "", mb

    # Output Excel has ONLY newly created pass accounts (g1, g4)
    done = gmail_mode_store.excel_done_emails(out_path)
    assert done == {"g1@gmail.com", "g4@gmail.com"}, done
    # Pending keeps ONLY transient failure g2 (g1/g4 passed, g3 existing, g5 otp_timeout skipped)
    assert gmail_mode_store.pending_gmails(all_emails, out_path) == ["g2@gmail.com"]
    counts = gmail_mode_store.gmail_counts(all_emails, out_path)
    assert counts == {
        "total": 5,
        "pending": 1,
        "passed": 2,
        "existing": 1,
        "otp_timeout": 1,
    }, counts

    import browser_helper

    assert browser_helper.GMAIL_CODE_TIMEOUT_SECONDS == 120

    # Legacy stores must remain completely untouched
    assert not storage.ACCOUNTS_DB_FILE.exists(), "Legacy accounts.db must not be touched"
    assert not storage.META_SPREADSHEET_FILE.exists(), "Legacy meta_accounts.xlsx must not be touched"

    events = []
    while True:
        try:
            events.append(coord.events.get_nowait())
        except queue.Empty:
            break
    finished = [payload for kind, payload in events if kind == "finished"]
    assert finished == [(2, 3, False)], finished


def test_gmail_tab_ui_smoke():
    """Smoke test instantiating MainWindow with the new isolated GmailTab."""
    try:
        import tkinter as tk

        probe = tk.Tk()
        probe.withdraw()
        probe.destroy()
    except Exception:
        print("[SKIP] test_gmail_tab_ui_smoke (no display)")
        return

    from ui.main_window import MainWindow

    app = MainWindow()
    app.withdraw()
    try:
        tabs = [app.notebook.tab(tab_id, "text") for tab_id in app.notebook.tabs()]
        assert "Gmail (Mail tổng)" in tabs, tabs
        app.set_running(True)
        app.gmail_tab.set_invite("ABC123")
        assert app.gmail_tab.invite_entry.get() == "ABC123"
        app.set_running(False)
    finally:
        app.destroy()


def test_wait_for_blue_continue_before_filling_email():
    """Verify _open_signup_and_submit_email waits until the blue Continue button
    renders before typing the email, and re-fills if the input is cleared once."""
    from playwright.sync_api import sync_playwright
    import browser_helper

    html_doc = """<!doctype html>
    <html><body>
      <div>Log in or create an account</div>
      <input id="email" placeholder="Mobile number or email" />
      <button id="cont" disabled style="width:240px;height:44px;background-color:#cccccc;color:#fff;">Continue</button>
      <script>
        window.__typedBeforeBlue = false;
        window.__wipedOnce = false;
        const inp = document.getElementById('email');
        const btn = document.getElementById('cont');
        inp.addEventListener('input', () => {
          if (btn.disabled) {
            window.__typedBeforeBlue = true;
            inp.value = '';
          } else if (!window.__wipedOnce) {
            window.__wipedOnce = true;
            setTimeout(() => { inp.value = ''; }, 100);
          }
        });
        setTimeout(() => {
          btn.disabled = false;
          btn.style.backgroundColor = 'rgb(0, 100, 224)';
        }, 700);
      </script>
    </body></html>"""

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True)
        try:
            page = browser.new_page()
            orig_goto = page.goto

            def fake_goto(_url, **_kw):
                page.set_content(html_doc)

            page.goto = fake_goto
            try:
                cont = browser_helper._open_signup_and_submit_email(
                    page, "fresh_user@gmail.com"
                )
            finally:
                page.goto = orig_goto

            assert page.evaluate("() => window.__typedBeforeBlue") is False, (
                "Email was typed before the blue Continue button appeared!"
            )
            assert page.evaluate("() => document.getElementById('email').value") == "fresh_user@gmail.com"
            assert cont.count() == 1
        finally:
            browser.close()


def main():
    tests = [
        test_imap_header_body_spam_and_multilane_isolation,
        test_new_only_meta_email_classification,
        test_gmail_mode_store_parsing_import_excel_and_skip,
        test_coordinator_gmail_mode_multilane_and_isolation,
        test_gmail_tab_ui_smoke,
        test_wait_for_blue_continue_before_filling_email,
    ]
    failed = 0
    for fn in tests:
        try:
            fn()
            print(f"[PASS] {fn.__name__}")
        except Exception as error:
            failed += 1
            print(f"[FAIL] {fn.__name__}: {type(error).__name__}: {error}")
    if failed:
        sys.exit(1)
    print(f"All {len(tests)} Gmail mode tests passed.")


if __name__ == "__main__":
    main()
