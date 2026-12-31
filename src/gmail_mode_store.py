"""Isolated storage and state management for the Gmail + Master Mailbox mode.

All configuration, Gmail list, usage tracking, invite chain seed, and Excel
export live in dedicated files completely separate from the legacy temp-mail
accounts.db, accounts.xlsx, and meta_accounts.xlsx files.
"""

from datetime import datetime
import json
from pathlib import Path
import re
import time

import keyring
from openpyxl import Workbook, load_workbook

import paths


GMAIL_MASTER_SERVICE = "MuseAIHelper:gmail_master"
GMAIL_MASTER_PASSWORD_FIELD = "app_password"

GMAIL_CONFIG_FILE = "gmail_mode_config.json"
GMAIL_LIST_FILE = "gmail_list.txt"
GMAIL_USED_FILE = "gmail_used.json"
GMAIL_INVITE_FILE = "invite_gmail.txt"
GMAIL_PROXIES_FILE = "proxies_gmail.txt"
GMAIL_BAD_PROXIES_FILE = "bad-proxies-gmail.txt"

DEFAULT_OUTPUT_EXCEL = paths.APP_DATA / "gmail_accounts.xlsx"

GMAIL_EXCEL_HEADERS = [
    "Thời gian tạo",
    "Email Gmail",
    "Mail tổng",
    "Cookie phiên đăng nhập",
    "Mã mời",
    "Thời gian lấy cookie",
]

_EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")


def load_config():
    """Load persisted master Gmail configuration (excluding App Password)."""
    default = {
        "master_email": "",
        "imap_host": "imap.gmail.com",
        "imap_port": 993,
        "output_excel": str(DEFAULT_OUTPUT_EXCEL),
    }
    config_path = paths.data_file(GMAIL_CONFIG_FILE)
    try:
        data = json.loads(config_path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return default
    if not isinstance(data, dict):
        return default
    merged = dict(default)
    for key in ("master_email", "imap_host", "output_excel"):
        if isinstance(data.get(key), str) and data.get(key).strip():
            merged[key] = data[key].strip()
    try:
        port = int(data.get("imap_port") or 993)
        if 1 <= port <= 65535:
            merged["imap_port"] = port
    except (TypeError, ValueError):
        pass
    return merged


def save_config(master_email="", imap_host="imap.gmail.com", imap_port=993, output_excel=""):
    """Persist master Gmail configuration (never writes App Password to disk)."""
    current = load_config()
    if master_email is not None:
        current["master_email"] = str(master_email).strip()
    if imap_host:
        current["imap_host"] = str(imap_host).strip()
    try:
        port = int(imap_port or 993)
        if 1 <= port <= 65535:
            current["imap_port"] = port
    except (TypeError, ValueError):
        pass
    if output_excel:
        current["output_excel"] = str(output_excel).strip()
    config_path = paths.data_file(GMAIL_CONFIG_FILE)
    config_path.write_text(
        json.dumps(current, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    return current


def load_master_app_password():
    """Load the master Gmail App Password from Windows Credential Manager."""
    try:
        value = keyring.get_password(
            GMAIL_MASTER_SERVICE, GMAIL_MASTER_PASSWORD_FIELD
        )
    except Exception:
        value = None
    return (value or "").strip()


def save_master_app_password(password):
    """Store the master Gmail App Password in Windows Credential Manager."""
    cleaned = re.sub(r"\s+", "", str(password or ""))
    keyring.set_password(
        GMAIL_MASTER_SERVICE, GMAIL_MASTER_PASSWORD_FIELD, cleaned
    )


def parse_gmail_lines(raw_text):
    """Extract unique email addresses in order from pasted multi-line text.

    Accepts plain emails as well as delimited lines like `email|pass` or
    `email:pass` by taking the first valid email token on each line.
    """
    seen = set()
    emails = []
    for line in str(raw_text or "").splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        match = _EMAIL_RE.search(line)
        if not match:
            continue
        address = match.group(0).strip()
        key = address.lower()
        if key not in seen:
            seen.add(key)
            emails.append(address)
    return emails


def load_gmail_list_text():
    """Read the saved raw Gmail list text."""
    try:
        return paths.data_file(GMAIL_LIST_FILE).read_text(encoding="utf-8")
    except OSError:
        return ""


def save_gmail_list_text(raw_text):
    """Save the Gmail list text (one normalized email per line)."""
    emails = parse_gmail_lines(raw_text)
    target = paths.data_file(GMAIL_LIST_FILE)
    if emails:
        target.write_text("\n".join(emails) + "\n", encoding="utf-8")
    elif target.exists():
        try:
            target.unlink()
        except OSError:
            pass
    return emails


def import_gmails_from_file(file_path):
    """Import email addresses from a .txt, .csv, or .xlsx file."""
    path = Path(file_path)
    if not path.is_file():
        raise RuntimeError(f"File not found: {path}")
    suffix = path.suffix.lower()
    if suffix == ".xlsx":
        workbook = load_workbook(path, read_only=True, data_only=True)
        try:
            chunks = []
            for sheet in workbook.worksheets:
                for row in sheet.iter_rows(values_only=True):
                    if not row:
                        continue
                    for cell in row:
                        if cell is not None:
                            text = str(cell).strip()
                            if "@" in text:
                                chunks.append(text)
            return parse_gmail_lines("\n".join(chunks))
        finally:
            workbook.close()
    raw = path.read_text(encoding="utf-8", errors="replace")
    return parse_gmail_lines(raw)


def load_used_map():
    """Load dict mapping lowercased email -> {status, updated_at}."""
    path = paths.data_file(GMAIL_USED_FILE)
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    if not isinstance(data, dict):
        return {}
    cleaned = {}
    for key, val in data.items():
        if isinstance(key, str) and "@" in key and isinstance(val, dict):
            cleaned[key.strip().lower()] = val
    return cleaned


def save_used_map(mapping):
    """Persist the used Gmail status map atomically."""
    path = paths.data_file(GMAIL_USED_FILE)
    tmp = path.with_suffix(".json.tmp")
    tmp.write_text(
        json.dumps(mapping, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    tmp.replace(path)


def mark_gmail_done(email, status="done"):
    """Record a Gmail as completed so future runs skip it automatically."""
    key = (email or "").strip().lower()
    if not key:
        return
    mapping = load_used_map()
    mapping[key] = {
        "status": status,
        "updated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
    }
    save_used_map(mapping)


def reset_used_map():
    """Clear the tracked used Gmail history file."""
    path = paths.data_file(GMAIL_USED_FILE)
    if path.exists():
        path.unlink()


def excel_done_emails(output_excel_path):
    """Return lowercased emails already saved in the dedicated Gmail Excel file."""
    path = Path(output_excel_path) if output_excel_path else None
    if path is None or not path.is_file():
        return set()
    try:
        workbook = load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return set()
    try:
        sheet = workbook.active
        if sheet is None:
            return set()
        try:
            header = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True))
        except StopIteration:
            return set()
        email_col = None
        for idx, val in enumerate(header or (), start=1):
            if isinstance(val, str) and val.strip() in ("Email Gmail", "Email"):
                email_col = idx
                break
        if email_col is None:
            email_col = 2
        done = set()
        for row in sheet.iter_rows(min_row=2, values_only=True):
            if not row or len(row) < email_col:
                continue
            val = str(row[email_col - 1] or "").strip().lower()
            if "@" in val:
                done.add(val)
        return done
    except Exception:
        return set()
    finally:
        workbook.close()


def completed_emails(output_excel_path=""):
    """Union of emails marked done/existing/otp_timeout in gmail_used.json and saved in Excel."""
    used = {
        email
        for email, meta in load_used_map().items()
        if meta.get("status") in ("done", "existing", "otp_timeout")
    }
    if output_excel_path:
        used |= excel_done_emails(output_excel_path)
    return used


def gmail_counts(all_gmails, output_excel_path=""):
    """Return breakdown counts for the Gmail list: total, pending, passed, existing, otp_timeout."""
    used_map = load_used_map()
    excel_done = excel_done_emails(output_excel_path) if output_excel_path else set()
    passed = 0
    existing = 0
    otp_timeout = 0
    pending = 0
    for email in all_gmails:
        key = email.strip().lower()
        meta = used_map.get(key) or {}
        if key in excel_done or meta.get("status") == "done":
            passed += 1
        elif meta.get("status") == "existing":
            existing += 1
        elif meta.get("status") == "otp_timeout":
            otp_timeout += 1
        else:
            pending += 1
    return {
        "total": len(all_gmails),
        "pending": pending,
        "passed": passed,
        "existing": existing,
        "otp_timeout": otp_timeout,
    }


def pending_gmails(all_gmails, output_excel_path=""):
    """Filter out Gmails already registered (pass) or detected as existing accounts."""
    done = completed_emails(output_excel_path)
    return [email for email in all_gmails if email.strip().lower() not in done]


def append_gmail_account_row(
    output_excel_path,
    email,
    master_email="",
    cookie="",
    invite="",
):
    """Append a registered Gmail Muse account to the dedicated Excel sheet.

    Uses an atomic temporary file save with 3 retries and a pending backup
    file if Excel currently holds a lock on the target workbook.
    """
    target = Path(output_excel_path) if output_excel_path else DEFAULT_OUTPUT_EXCEL
    pending_file = target.with_name(f"{target.stem}.pending{target.suffix}")
    temp_file = target.with_name(f"{target.stem}.tmp{target.suffix}")
    try:
        target.parent.mkdir(parents=True, exist_ok=True)
        base_file = pending_file if pending_file.exists() else target
        if base_file.exists():
            workbook = load_workbook(base_file)
            sheet = workbook.active
            for col_idx, header in enumerate(GMAIL_EXCEL_HEADERS, start=1):
                cell = sheet.cell(row=1, column=col_idx)
                if not cell.value:
                    cell.value = header
        else:
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Gmail Accounts"
            sheet.append(list(GMAIL_EXCEL_HEADERS))

        now = datetime.now().astimezone().isoformat(timespec="seconds")
        sheet.append(
            [
                now,
                email,
                master_email,
                cookie,
                invite,
                now if cookie else "",
            ]
        )

        written = False
        last_error = None
        for _ in range(3):
            try:
                workbook.save(temp_file)
                temp_file.replace(target)
                written = True
                break
            except PermissionError as error:
                last_error = error
                time.sleep(1)

        if written:
            if pending_file.exists():
                try:
                    pending_file.unlink()
                except OSError:
                    pass
            mark_gmail_done(email, status="done")
        else:
            pending_tmp = target.with_name(f"{target.stem}.pending.tmp{target.suffix}")
            try:
                workbook.save(pending_tmp)
                pending_tmp.replace(pending_file)
            except Exception:
                pass
            mark_gmail_done(email, status="done")
            raise RuntimeError(
                f"File {target.name} đang bị khóa (thường do đang mở trong Excel). "
                f"Dòng này đã được giữ tạm ở {pending_file.name} và sẽ tự gộp "
                "ở lần ghi thành công tiếp theo."
            ) from last_error
    except RuntimeError:
        raise
    except Exception as error:
        raise RuntimeError(f"Không ghi được file Excel: {error}") from error
    finally:
        if temp_file.exists():
            try:
                temp_file.unlink()
            except OSError:
                pass


def load_gmail_invite():
    """Read the isolated invite seed for Gmail mode."""
    try:
        raw = paths.data_file(GMAIL_INVITE_FILE).read_text(encoding="utf-8").strip()
    except OSError:
        return ""
    return raw.splitlines()[0].strip().upper() if raw else ""


def save_gmail_invite(code):
    """Save the isolated invite seed for Gmail mode."""
    cleaned = (code or "").strip().upper()
    target = paths.data_file(GMAIL_INVITE_FILE)
    if cleaned:
        target.write_text(cleaned + "\n", encoding="utf-8")
    elif target.exists():
        try:
            target.unlink()
        except OSError:
            pass
    return cleaned


def last_invite_from_gmail_excel(output_excel_path):
    """Read the most recent invite code from the dedicated Gmail Excel file."""
    path = Path(output_excel_path) if output_excel_path else None
    if path is None or not path.is_file():
        return ""
    try:
        workbook = load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return ""
    try:
        sheet = workbook.active
        if sheet is None:
            return ""
        try:
            header = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True))
        except StopIteration:
            return ""
        invite_col = None
        for idx, val in enumerate(header or (), start=1):
            if isinstance(val, str) and val.strip() == "Mã mời":
                invite_col = idx
                break
        if invite_col is None:
            return ""
        latest = ""
        for row in sheet.iter_rows(min_row=2, values_only=True):
            if not row or len(row) < invite_col:
                continue
            val = str(row[invite_col - 1] or "").strip().upper()
            if val:
                latest = val
        return latest
    except Exception:
        return ""
    finally:
        workbook.close()
