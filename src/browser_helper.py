import json
import re
import secrets
import string
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid
from datetime import date
from pathlib import Path

import keyring

import capsolver
import mail_providers
import paths
import storage


# Ép stdout/stderr sang UTF-8. Trên Windows, print() tiếng Việt vào pipe
# mặc định dùng bảng mã console (charmap) và sập ngay ở dòng trạng thái
# đầu tiên — trước cả khi kịp điền email vào form.
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


SIGNUP_URL = "https://muse.ai/"
# Đăng ký tài khoản Meta (chế độ --meta): vào meta.ai rồi đăng
# ký qua auth.meta.com, KHÔNG qua Muse.ai. Luồng này chạy hoàn
# toàn tự động (CAPTCHA giải qua CapSolver, selfie up từ file)
# theo thứ tự sư huynh đi tay và ghi lại 2026-11-13.
META_URL = "https://www.meta.ai/"
META_AUTH_HOST = "auth.meta.com"
# CapSolver API key lưu trong Windows Credential Manager (app
# chính lưu qua ô CapSolver, helper chỉ đọc — không in ra log).
CAPSOLVER_SERVICE = "MuseAIHelper:capsolver"
CAPSOLVER_KEY_FIELD = "api_key"
# Thời gian chờ tối đa cho chặng sau OTP trong luồng Meta
# (CAPTCHA + selfie + vào tài khoản): 7 phút.
META_POST_OTP_TIMEOUT_SECONDS = 420
# Trang đăng ký Meta không đổi URL lẫn chữ trong từng này giây
# thì coi là đứng im: bỏ proxy để luồng đó đi tiếp, không để
# một luồng ngồi lì trong khi các luồng khác vẫn chạy.
_META_STALL_SECONDS = 25
# Tải lại trang khi Meta lỗi (chủ trương 2026-11-13 16:17): chưa
# gửi mặt thì tối đa 5 lần (cả lúc mới mở trang lẫn khi đang làm
# dở trước bước selfie); gửi mặt xong thì tối đa 20 lần.
_META_RELOADS_BEFORE_SELFIE = 5
_META_RELOADS_AFTER_SELFIE = 20
# API native của muse.ai (phần auth mà trang đăng ký tự gọi).
# Chỉ gọi được TỪ TRONG trình duyệt (fetch cùng origin) — gọi
# từ ngoài bằng curl bị 403 Forbidden ngay từ send-otp (đã thử
# 2026-11-12).
NATIVE_AUTH_BASE = "https://muse.ai/api/auth/native"
# Đường đăng nhập/đăng ký Muse có dùng API auth native không.
# False (mặc định từ 2026-11-13, theo lệnh sư huynh): bấm nút DOM
# như mọi khi — điền form rồi bấm Continue / điền mã / điền hồ sơ
# / bấm Confirm. Lý do tắt: đường API đồng bộ phiên bằng form
# bootstrap nên trình duyệt đi qua các URL callback của Meta, nhìn
# như lượt chạy Muse chạy sang Meta. True: bật lại đường API
# (send-otp / confirm-otp / register-completion từ trong trình
# duyệt). Lưu ý: đường API chấp nhận mã OTP của temp mail, còn
# luồng bấm nút thì Meta chặn temp mail ở bước xác nhận mã — đó là
# lý do đường API ra đời (2026-11-12). Đăng nhập bằng tài khoản
# Meta đã đăng ký thì bấm nút vẫn chạy tốt như sư huynh đi tay.
USE_NATIVE_AUTH_API = False
# Hậu tố file riêng của luồng song song: "" = luồng duy
# nhất/luồng 1 (proxy.txt, redeem.txt như cũ); "-2".."-5"
# khi app chính chạy nhiều luồng (proxy-2.txt, ...).
# main() gán từ tham số dòng lệnh thứ 4.
LANE_SUFFIX = ""
# Chế độ IP máy (VPN): proxy.txt chứa câu "DIRECT" thì helper
# chạy Chromium thẳng, không qua proxy. main() gán từ _load_proxy().
DIRECT_MODE = False
# Kho thẻ: thẻ nằm ở FILE cards.json (xem storage — DPAPI nếu có),
# danh mục kho nằm ở file vault.json (app chính quản lý). Helper
# đọc qua storage; thẻ chưa chuyển sang file thì storage đọc dự
# phòng từ Credential Manager cũ, thẻ đơn cũ cũng vậy.
CODE_TIMEOUT_SECONDS = 180
GMAIL_CODE_TIMEOUT_SECONDS = 120
PAGE_TIMEOUT_MS = 45000
BUTTON_TIMEOUT_MS = 90000
BUTTON_READY_TIMEOUT_MS = 30000
UI_SETTLE_MS = 700


def _status(message):
    print(message, flush=True)


def _short_error(error):
    """Dòng lỗi NGẮN một dòng cho log.

    Lỗi Playwright mang theo cả một "Call log" nhiều dòng; in
    nguyên văn là lý do thật bị chôn ở cuối và người dùng copy
    log không thấy được. Chỉ lấy dòng đầu tiên, cắt 200 ký tự.
    """
    text = str(error).strip()
    first = text.splitlines()[0] if text else repr(error)
    return first[:200]


def _load_proxy():
    """Đọc proxy tuỳ chọn từ file proxy.txt nằm cạnh script.

    Một dòng duy nhất, một trong ba dạng:
    host:port:username:password, http://username:password@host:port,
    hoặc câu đánh dấu DIRECT (chế độ IP máy: chạy thẳng qua IP
    của máy, không qua proxy — trả về chuỗi "DIRECT" để main()
    phân biệt với "không có proxy").
    Không có file (hoặc file trống / dòng không đọc được) → None,
    và main() sẽ huỷ lượt chạy vì đăng ký bắt buộc phải qua proxy
    hoặc qua IP máy. Chỉ lưu lượng Chromium (muse.ai) đi qua
    proxy; dịch vụ temp mail vẫn đi thẳng.
    """
    try:
        raw = paths.data_file(f"proxy{LANE_SUFFIX}.txt").read_text(
            encoding="utf-8"
        ).strip()
    except OSError:
        return None
    if not raw:
        return None
    line = raw.splitlines()[0].strip()
    if line.upper() == "DIRECT":
        return "DIRECT"
    if line.startswith(("http://", "https://")):
        parsed = urllib.parse.urlparse(line)
        if not parsed.hostname or not parsed.port:
            return None
        proxy = {
            "server": f"{parsed.scheme}://{parsed.hostname}:{parsed.port}"
        }
        if parsed.username:
            proxy["username"] = urllib.parse.unquote(parsed.username)
        if parsed.password:
            proxy["password"] = urllib.parse.unquote(parsed.password)
        return proxy
    parts = line.split(":")
    if len(parts) < 2:
        return None
    proxy = {"server": f"http://{parts[0]}:{parts[1]}"}
    if len(parts) >= 4:
        proxy["username"] = parts[2]
        proxy["password"] = ":".join(parts[3:])
    return proxy


def _short_error(error):
    """Rút gọn lỗi Playwright thành một dòng dễ đọc trong log."""
    text = str(error).split("Call log:")[0].strip().splitlines()
    first = text[0] if text else error.__class__.__name__
    return first[:200]


def _classify_after_profile(page, timeout_seconds=45):
    """Phân loại màn hình xuất hiện sau khi gửi form hồ sơ.

    Trả về:
    - "waitlist": màn hình "Join the waitlist" — Muse chưa khả dụng ở
      khu vực của IP hiện tại, đăng ký coi như THẤT BẠI.
    - "card": màn hình nhập thẻ — đăng ký đi đúng hướng; phải hoàn
      tất bước nhập thẻ nữa mới tính là THÀNH CÔNG.
    - "error": hộp thoại "Something went wrong — You can't create a
      new account right now": IP hiện tại đang bị Meta chặn tạo tài
      khoản. THẤT BẠI ngay, và proxy đó bị đánh dấu bỏ.
    - "unknown": hết thời gian chờ mà không thấy các màn hình trên.
    """
    waitlist_markers = ("join the waitlist", "available in your country")
    card_markers = (
        "card number",
        "card details",
        "enter your card",
        "add a card",
        "payment method",
    )
    error_markers = (
        "something went wrong",
        "create a new account right now",
    )
    deadline = time.monotonic() + timeout_seconds
    while time.monotonic() < deadline:
        if page.is_closed():
            return "unknown"
        _accept_site_cookies(page)
        _reject_facebook_proxy(page)
        try:
            text = page.locator("body").inner_text(timeout=3000).lower()
        except Exception:
            text = ""
        if any(marker in text for marker in error_markers):
            return "error"
        if any(marker in text for marker in waitlist_markers):
            return "waitlist"
        if _identity_card_gate(page, text):
            # "Confirm it's you with a card": chưa phải form thẻ,
            # bước nhập thẻ sẽ bấm Add card rồi điền.
            return "card"
        if _age_method_chooser_visible(page, text):
            # "Confirm your age" với nút Use a credit card, chưa
            # có form thẻ. Bấm thẻ rồi mới coi là bước nhập thẻ.
            if _open_card_form_from_age_chooser(page):
                return "card"
        if any(marker in text for marker in card_markers):
            return "card"
        page.wait_for_timeout(1200)
    return "unknown"


def _card_add_blocked(page):
    """Hộp thoại "Unable to Add Card" — thẻ đã gắn quá nhiều
    tài khoản quảng cáo. Hộp thoại nằm đè lên form thẻ, nên
    chữ "payment method" vẫn còn trên trang: phải nhận hộp
    thoại này trước khi kết luận bước thẻ xong hay chưa."""
    try:
        text = page.locator("body").inner_text(timeout=2000).lower()
    except Exception:
        return False
    return (
        "unable to add card" in text or "too many ad accounts" in text
    )


def _dismiss_card_blocked_dialog(page):
    """Bấm đúng nút OK. Không bấm Learn more."""
    try:
        button = page.get_by_role("button", name="OK", exact=True)
    except Exception:
        button = None
    target = _first_visible(button) if button is not None else None
    if target is None:
        _status("Không thấy nút OK trên hộp thoại Unable to Add Card.")
        return False
    try:
        target.click(timeout=5000)
    except Exception as error:
        _status(f"Không bấm được OK: {_short_error(error)}")
        return False
    _status("Đã bấm OK — không bấm Learn more.")
    try:
        page.wait_for_timeout(600)
    except Exception:
        pass
    return True


def _card_id_for_step(card_id):
    """Id thẻ đang điền, cùng thứ tự ưu tiên với _saved_card."""
    if card_id:
        return card_id
    active = _vault_active_card_id()
    if active and storage._load_vault_card(active):
        return active
    for vault_id in _vault_card_ids():
        if storage._load_vault_card(vault_id):
            return vault_id
    return ""


def _card_is_full(card_id):
    """Thẻ đã bị đánh dấu full trên kho (kể cả do luồng khác
    vừa ghi). Đọc lại file mỗi lần — bộ nhớ của helper không
    biết các luồng kia vừa làm gì."""
    if not card_id:
        return False
    try:
        entries = storage._load_vault()
    except Exception:
        return False
    for entry in entries:
        if entry.get("id") != card_id:
            continue
        try:
            limit = int(entry.get("limit") or 0)
            used = int(entry.get("used") or 0)
        except (TypeError, ValueError):
            return False
        return limit > 0 and used >= limit
    return False


def _next_open_card_id(skip_ids):
    """Thẻ kế trong kho còn dùng được (chưa full, chưa thử ở
    bước thẻ này). "" khi kho hết thẻ."""
    try:
        entries = storage._load_vault()
    except Exception:
        return ""
    for entry in entries:
        cid = entry.get("id") or ""
        if not cid or cid in skip_ids:
            continue
        try:
            limit = int(entry.get("limit") or 0)
            used = int(entry.get("used") or 0)
        except (TypeError, ValueError):
            limit, used = 0, 0
        if limit > 0 and used >= limit:
            continue
        if storage._load_vault_card(cid):
            return cid
    return ""


def _wait_for_card_step_done(page, timeout_seconds=240, card=None):
    """Chờ người dùng tự nhập thẻ + ZIP US trong cửa sổ Chromium.

    Tool không nhận và không tự điền thông tin thẻ. Bước thẻ coi như
    xong khi các dấu hiệu của form thẻ biến mất khỏi trang qua hai lần
    kiểm tra liên tiếp (tránh tính nhầm lúc trang đang chuyển cảnh).
    Hộp thoại "Unable to Add Card" trả về "rejected" ngay — form
    thẻ vẫn nằm phía sau nên không được tính là xong.
    "Too many attempts" trả về "retry": tải lại trang rồi điền
    lại chính thẻ đó, không đánh dấu full.
    "Something went wrong / We're having trouble completing
    your request" sau khi bấm Confirm trả về "proxy": bỏ proxy,
    không đánh dấu thẻ full.
    Trả về "done", "retry", "rejected", "proxy", "waitlist",
    "closed" hoặc "timeout".
    """
    waitlist_markers = ("join the waitlist", "available in your country")
    card_markers = (
        "card number",
        "card details",
        "enter your card",
        "add a card",
        "payment method",
    )
    deadline = time.monotonic() + timeout_seconds
    clear_polls = 0
    identity_started = False
    while time.monotonic() < deadline:
        if page.is_closed():
            return "closed"
        _accept_site_cookies(page)
        try:
            text = page.locator("body").inner_text(timeout=3000).lower()
        except Exception:
            text = ""
        if "having trouble completing your request" in text:
            return "proxy"
        if _try_again_failure(text):
            # Hộp "Something went wrong" + nút Try again: lỗi
            # proxy, không phải thẻ bị từ chối. Không bấm Try
            # again, không tính lượt dùng thẻ.
            return "try-again"
        if (
            "too many attempts" in text
            or "too many failed attempts" in text
        ):
            return "retry"
        if (
            "unable to add card" in text
            or "too many ad accounts" in text
        ):
            return "rejected"
        if any(marker in text for marker in waitlist_markers):
            return "waitlist"
        if _age_method_chooser_visible(page, text):
            # Chưa vào form thẻ: bấm Use a credit card, không
            # được tính là bước thẻ đã xong.
            clear_polls = 0
            _click_use_credit_card(page)
            page.wait_for_timeout(500)
            continue
        plain = _plain(text)
        if _identity_card_gate(page, text) or "couldn't find your card" in plain:
            # Màn "Confirm it's you with a card". Không bấm
            # "I've added my card" khi chưa thêm thẻ — trang sẽ
            # báo "We couldn't find your card". Phải bấm Add card,
            # điền form rồi Submit payment trước.
            clear_polls = 0
            missing = "couldn't find your card" in plain
            paying = (
                "confirm you're a real person" in plain
                or "submit payment" in plain
            )
            if card is not None and not identity_started:
                identity_started = True
                _finish_identity_card_check(page, card)
            elif card is None and not identity_started:
                identity_started = True
                _click_named_button(page, "Add card")
            elif not missing and not paying:
                if _click_named_button(page, "I've added my card"):
                    _status("Đã bấm I've added my card.")
            page.wait_for_timeout(500)
            continue
        if text and not any(marker in text for marker in card_markers):
            clear_polls += 1
            if clear_polls >= 2:
                return "done"
        else:
            clear_polls = 0
        page.wait_for_timeout(1500)
    return "timeout"


_CARD_FORM_MARKERS = (
    "card number",
    "card details",
    "enter your card",
    "add a card",
    "payment method",
)


def _card_form_visible(page):
    """Form nhập thẻ có đang hiện trên màn hình không."""
    try:
        text = page.locator("body").inner_text(timeout=2000).lower()
    except Exception:
        return False
    return any(marker in text for marker in _CARD_FORM_MARKERS)


def _plain(text):
    return (
        (text or "")
        .lower()
        .replace("\u2019", "'")
        .replace("\u2018", "'")
    )


def _identity_card_gate(page, body_text=None):
    """Màn Meta "Confirm it's you with a card".

    Có nút Add card và nút "I've added my card" (xám cho tới
    khi thẻ được thêm). Chưa phải form số thẻ.
    """
    if body_text is None:
        try:
            body_text = page.locator("body").inner_text(timeout=2000)
        except Exception:
            return False
    text = _plain(body_text)
    if "confirm it's you with a card" in text:
        return True
    return "i've added my card" in text and "temporary charge" in text


def _click_named_button(page, name):
    """Bấm một nút đúng tên, đang hiện và đang bật.

    Nút có mặt nhưng đang xám thì không bấm, kể cả khi chữ
    đó còn nằm trong nội dung trang.
    """
    try:
        buttons = page.get_by_role("button", name=name, exact=True)
        count = buttons.count()
    except Exception:
        count = 0
    if count:
        target = _first_visible(buttons)
        if target is None:
            return False
        try:
            target.click(timeout=5000)
        except Exception:
            return False
        return True
    try:
        target = _first_visible(page.get_by_text(name, exact=True))
    except Exception:
        target = None
    if target is None:
        return False
    try:
        target.click(timeout=5000)
    except Exception:
        return False
    return True


def _page_scopes(page):
    scopes = [page]
    try:
        for frame in page.frames:
            if frame not in scopes:
                scopes.append(frame)
    except Exception:
        pass
    return scopes


def _scope_text(scope):
    try:
        return _plain(scope.locator("body").inner_text(timeout=1500))
    except Exception:
        return ""


def _payment_dialog_scope(page):
    """Hộp "Confirm you're a real person" sau khi bấm Add card.

    Có ô Card number / MM/YY / CVV / ZIP và nút Submit payment.
    Có thể nằm trong khung con.
    """
    for scope in _page_scopes(page):
        text = _scope_text(scope)
        if "confirm you're a real person" in text or (
            "submit payment" in text and "card number" in text
        ):
            return scope
    return None


def _finish_identity_card_check(page, card):
    """Bấm Add card, điền hộp Submit payment, rồi I've added my card.

    Không bấm I've added my card khi trang còn báo
    "We couldn't find your card".
    """
    _accept_site_cookies(page)
    scope = _payment_dialog_scope(page)
    popup = None
    if scope is None:
        _status(
            "Màn xác minh thẻ — bấm Add card, rồi điền thẻ "
            "và bấm Submit payment."
        )
        clicked = False
        try:
            with page.expect_popup(timeout=2500) as caught:
                clicked = _click_named_button(page, "Add card")
            popup = caught.value
        except Exception:
            popup = None
        if not clicked:
            clicked = _click_named_button(page, "Add card")
        if not clicked:
            raise RuntimeError(
                "Màn xác minh thẻ không bấm được nút Add card."
            )
        deadline = time.monotonic() + 25
        while time.monotonic() < deadline:
            if page.is_closed():
                raise RuntimeError(
                    "Cửa sổ đã đóng sau khi bấm Add card."
                )
            _accept_site_cookies(page)
            scope = _payment_dialog_scope(popup or page)
            if scope is None and popup is not None:
                scope = _payment_dialog_scope(page)
            if scope is not None:
                break
            target = popup if popup is not None else page
            form_text = _scope_text(target)
            if (
                _card_form_visible(target)
                and "couldn't find your card" not in form_text
            ):
                scope = target
                break
            page.wait_for_timeout(400)
        else:
            raise RuntimeError(
                "Đã bấm Add card nhưng không thấy form nhập thẻ."
            )
    _fill_card_form(scope, card)
    deadline = time.monotonic() + 30
    while time.monotonic() < deadline:
        if page.is_closed():
            raise RuntimeError(
                "Cửa sổ đã đóng trước khi bấm I've added my card."
            )
        _accept_site_cookies(page)
        text = _scope_text(page)
        if "couldn't find your card" in text or _payment_dialog_scope(page):
            page.wait_for_timeout(500)
            continue
        if _click_named_button(page, "I've added my card"):
            _status("Đã bấm I've added my card.")
            return True
        if not _identity_card_gate(page):
            return True
        page.wait_for_timeout(500)
    raise RuntimeError(
        "Đã nhập thẻ nhưng nút I've added my card vẫn chưa bấm được."
    )


def _age_method_chooser_visible(page, body_text=None):
    """Màn chọn cách xác nhận tuổi, đứng trước form nhập thẻ.

    "Confirm your age" với lựa chọn Use a credit card / Upload ID
    / Instagram / Facebook. Chưa có ô số thẻ. Form thẻ thật cũng
    có tiêu đề Confirm your age nhưng đã có "card number" — màn
    đó không phải màn chọn.
    """
    if body_text is None:
        try:
            body_text = page.locator("body").inner_text(timeout=2000)
        except Exception:
            return False
    text = (body_text or "").lower()
    if "confirm your age" not in text or "use a credit card" not in text:
        return False
    if any(marker in text for marker in _CARD_FORM_MARKERS):
        return False
    return True


def _click_use_credit_card(page):
    """Bấm đúng Use a credit card. Không bấm Upload ID, Instagram,
    Facebook. Trả True khi đã bấm."""
    for getter in (
        lambda: page.get_by_role(
            "button", name="Use a credit card", exact=False
        ),
        lambda: page.get_by_text("Use a credit card", exact=False),
    ):
        try:
            target = _first_visible(getter())
        except Exception:
            target = None
        if target is None:
            continue
        try:
            target.click(timeout=5000)
        except Exception as error:
            _status(
                "Không bấm được Use a credit card: "
                + _short_error(error)
            )
            return False
        _status(
            "Màn xác nhận tuổi — đã bấm Use a credit card, "
            "tiếp theo nhập thẻ."
        )
        return True
    return False


def _open_card_form_from_age_chooser(page, timeout_seconds=20):
    """Nếu đang ở màn chọn cách xác nhận tuổi thì bấm Use a
    credit card và chờ form thẻ. Không có màn đó thì không bấm
    gì. Trả True khi form thẻ đang hiện."""
    if _card_form_visible(page):
        return True
    if not _age_method_chooser_visible(page):
        return False
    if not _click_use_credit_card(page):
        return False
    deadline = time.monotonic() + timeout_seconds
    while time.monotonic() < deadline:
        if page.is_closed():
            return False
        if _card_form_visible(page):
            return True
        page.wait_for_timeout(400)
    return _card_form_visible(page)


def _do_card_step(page, card_id):
    """Bước nhập thẻ sau khi đã đăng nhập (chế độ tự động).

    Điền thẻ đã lưu (hoặc chờ nhập tay tối đa 4 phút) rồi chờ
    bước thẻ hoàn tất. Meta báo "Unable to Add Card" / quá
    nhiều tài khoản quảng cáo thì bấm OK, đánh dấu thẻ đó
    full và điền thẻ kế trong kho. Trả về True khi một thẻ
    được chấp nhận. Ném RuntimeError khi không hoàn tất được.
    """
    current = _card_id_for_step(card_id)
    tried = set()
    reloads = 0
    while True:
        if current and _card_is_full(current):
            tried.add(current)
            nxt = _next_open_card_id(tried)
            if not nxt:
                raise RuntimeError(
                    "Thẻ đã full và kho không còn thẻ khác."
                )
            _status(
                "Thẻ này đã full — không nhập lại, chuyển sang thẻ khác."
            )
            _status(f"CARD_SWITCH: {nxt}")
            current = nxt
            continue
        if _age_method_chooser_visible(page):
            if not _open_card_form_from_age_chooser(page):
                raise RuntimeError(
                    "Có màn xác nhận tuổi nhưng không mở được "
                    "form thẻ sau khi bấm Use a credit card."
                )
        card = _saved_card(current) if current else None
        auto_filled = False
        if _identity_card_gate(page):
            if card:
                if current:
                    tried.add(current)
                auto_filled = True
            else:
                _click_named_button(page, "Add card")
        elif card:
            if current:
                tried.add(current)
            _fill_card_form(page, card)
            auto_filled = True
        if auto_filled:
            card_outcome = _wait_for_card_step_done(
                page, timeout_seconds=120, card=card
            )
        else:
            _status(
                "Đã tới bước nhập thẻ — hãy nhập thẻ và ZIP US "
                "trong cửa sổ Chromium. Tool chờ tối đa 4 phút; "
                "thẻ được chấp nhận thì mới lưu tài khoản."
            )
            card_outcome = _wait_for_card_step_done(page, card=card)
        if card_outcome == "waitlist":
            _status(
                "WAITLIST: Muse hiện Join the waitlist — bỏ proxy, "
                "không tính lượt dùng thẻ, không bấm Join waitlist."
            )
            raise RuntimeError(
                "Join the waitlist — bỏ proxy, không tính lượt thẻ."
            )
        if card_outcome == "try-again":
            _status(
                "PROXY_BURN: Muse báo Something went wrong "
                "(Try again) — bỏ proxy, không tính lượt dùng thẻ, "
                "không bấm Try again."
            )
            raise RuntimeError(
                "Something went wrong — bỏ proxy, không tính lượt thẻ."
            )
        if card_outcome == "proxy":
            _dismiss_card_blocked_dialog(page)
            if current:
                _status(f"CARD_TROUBLE: {current}")
            _status(
                "PROXY_BURN: Sau bước điền thẻ, Muse báo "
                "'Something went wrong — We're having trouble "
                "completing your request.' — bỏ proxy này, "
                "đổi sang proxy khác."
            )
            raise RuntimeError(
                "Sau khi điền thẻ, Muse báo không hoàn tất được "
                "yêu cầu. Đã bỏ proxy, đổi sang proxy khác."
            )
        if card_outcome == "retry":
            if reloads >= 2:
                raise RuntimeError(
                    "Too many attempts vẫn còn sau khi tải lại "
                    "— bỏ bước thẻ của tài khoản này."
                )
            _dismiss_card_blocked_dialog(page)
            reloads += 1
            _status(
                "Too many attempts — bấm OK, tải lại trang "
                "và điền lại thẻ."
            )
            try:
                page.reload(
                    wait_until="domcontentloaded",
                    timeout=PAGE_TIMEOUT_MS,
                )
            except Exception as error:
                raise RuntimeError(
                    "Không tải lại được trang thẻ: "
                    + _short_error(error)
                ) from error
            form_deadline = time.monotonic() + 30
            while time.monotonic() < form_deadline:
                if page.is_closed():
                    raise RuntimeError(
                        "Cửa sổ đã đóng sau khi tải lại trang thẻ."
                    )
                if _card_form_visible(page):
                    break
                page.wait_for_timeout(500)
            else:
                raise RuntimeError(
                    "Tải lại xong không thấy form thẻ để điền lại."
                )
            continue
        if card_outcome == "rejected":
            _dismiss_card_blocked_dialog(page)
            if current:
                try:
                    storage._mark_vault_card_full(current)
                except Exception as error:
                    _status(
                        "Không ghi được trạng thái full của thẻ: "
                        + _short_error(error)
                    )
                _status(f"CARD_FULL: {current}")
            _status(
                "Thẻ bị quá nhiều tài khoản quảng cáo — "
                "đã bấm OK, đánh dấu full, nhập thẻ kế."
            )
            if _card_add_blocked(page):
                raise RuntimeError(
                    "Hộp thoại Unable to Add Card vẫn còn sau "
                    "khi bấm OK — không nhập thẻ kế lên hộp thoại này."
                )
            nxt = _next_open_card_id(tried)
            if not nxt:
                raise RuntimeError(
                    "Thẻ bị quá nhiều tài khoản quảng cáo và "
                    "kho không còn thẻ khác."
                )
            _status(f"CARD_SWITCH: {nxt}")
            current = nxt
            continue
        if card_outcome != "done":
            raise RuntimeError(
                "Chưa hoàn tất bước nhập thẻ "
                f"(kết quả chờ: {card_outcome}) — tài khoản "
                "không được lưu."
            )
        return True


def _do_card_step_if_present(page, card_id, settle_seconds=10):
    """Bước nhập thẻ CHỈ khi form thẻ thật sự hiện — dùng cho
    tài khoản đã đăng nhập sẵn qua màn liên kết.

    Đã vào giao diện chat Muse thì không có form thẻ — trả về
    False ngay, KHÔNG chờ, KHÔNG điền. Form thẻ chưa hiện mà
    cũng chưa vào giao diện thì chờ một lúc (trang đang chuyển
    cảnh); hết giờ mà vẫn không thấy form thẻ thì trả False.
    Trả về True khi đã hoàn tất bước thẻ.
    """
    try:
        if _is_muse_chat_ui(page):
            return False
    except Exception:
        pass
    deadline = time.monotonic() + settle_seconds
    while time.monotonic() < deadline:
        if page.is_closed():
            return False
        try:
            if _is_muse_chat_ui(page):
                return False
        except Exception:
            pass
        if _age_method_chooser_visible(page):
            if _open_card_form_from_age_chooser(page):
                return _do_card_step(page, card_id)
        if _identity_card_gate(page):
            return _do_card_step(page, card_id)
        if _card_form_visible(page):
            return _do_card_step(page, card_id)
        page.wait_for_timeout(1000)
    return False


def _profile_form_present(page):
    """Nhận diện form hồ sơ bằng NHIỀU dấu hiệu độc lập.

    Chỉ dựa vào role "heading" là không đủ tin cậy: trang có thể
    render tiêu đề bằng thẻ thường không có role heading, hoặc dấu
    nháy trong "What's" là nháy cong (’) khác với nháy thẳng trong
    code — cả hai đều khiến tool không thấy form dù nó đang hiển
    thị ngay trên màn hình. Vì vậy kiểm tra cả nội dung text của
    trang (không lệ thuộc dấu nháy hay loại thẻ) lẫn sự hiện diện
    của các ô nhập đặc trưng của form hồ sơ.
    """
    try:
        text = page.locator("body").inner_text(timeout=2000).lower()
    except Exception:
        text = ""
    if "finish creating your account" in text or "your birthday" in text:
        return True
    probes = (
        lambda: page.get_by_placeholder("First name", exact=True).count(),
        lambda: page.locator('select[autocomplete^="bday"]').count(),
        lambda: page.get_by_role(
            "combobox", name=re.compile(r"^(Month|Day|Year)$", re.I)
        ).count(),
    )
    for probe in probes:
        try:
            if probe():
                return True
        except Exception:
            pass
    return False


def _wait_for_profile_form(page, timeout_ms):
    """Chờ form hồ sơ xuất hiện — form này có HAI biến thể:

    - "Finish creating your account": có cả ô tên và ngày sinh.
    - "What's your birthday?": chỉ hỏi ngày sinh (ví dụ khi qua IP Mỹ).

    Trả về True ngay khi một trong hai biến thể hiện ra.
    """
    deadline = time.monotonic() + timeout_ms / 1000
    while time.monotonic() < deadline:
        if page.is_closed():
            return False
        if _profile_form_present(page):
            return True
        page.wait_for_timeout(500)
    return False


def _code_form_present(page):
    """Form nhập mã còn trên màn hình không (còn ô nhập mã là còn)."""
    try:
        fields = _verification_input(page)
        return bool(fields) and fields.count() > 0
    except Exception:
        return False


def _ensure_profile_form(page, email=None, allow_create_new=True):
    """Đưa trang tới form hồ sơ sau khi điền mã — KHÔNG bấm mò.

    Form mã tự gửi khi nhập đủ số nên thường trang tự sang form hồ
    sơ. Chỉ bấm Confirm khi form mã VẪN còn trên màn hình: nếu form
    mã đã biến mất mà form hồ sơ chưa nhận diện được, nút Confirm
    duy nhất còn lại trên màn hình là của form hồ sơ — bấm vào là
    gửi form hồ sơ còn trống (ngày sinh mặc định = ngày hôm nay,
    tuổi 0) và bị chặn dưới 18 tuổi. Trường hợp đó phải dừng và
    báo rõ, tuyệt đối không bấm.
    Màn "Continue with your Meta Account" có thể hiện thay cho
    form hồ sơ (Meta đã liên kết sẵn tài khoản) — xử lý nó trước:
    khớp email mới bấm Continue, không khớp thì bấm "Create new
    account" để tạo tài khoản mới (đang đăng ký).
    Trả về "logged-in" khi bấm Continue ở màn liên kết mà tài
    khoản đã đăng nhập sẵn và vào thẳng giao diện chat Muse —
    không còn form hồ sơ để điền nữa. Các trường hợp khác trả
    về None khi đã tới được form hồ sơ.
    """
    link = _handle_meta_account_link(page, email, allow_create_new)
    if link == "stop":
        raise RuntimeError(
            "Màn 'Continue with your Meta Account' hiện ra mà email "
            "không khớp email cần đăng nhập — dừng lại thay vì "
            "đăng nhập tài khoản cũ."
        )
    if link in ("continue", "create-new"):
        page.wait_for_timeout(1500)
        # Bấm Continue ở màn liên kết mà tài khoản đã đăng nhập
        # sẵn thì vào thẳng giao diện Muse — không còn form hồ
        # sơ để điền, cũng không điền lại.
        if _is_muse_chat_ui(page):
            _status(
                "Đã đăng nhập qua màn liên kết tài khoản Meta — "
                "tài khoản đã vào được Muse, bỏ qua các bước "
                "đăng nhập còn lại."
            )
            return "logged-in"
    if _wait_for_profile_form(page, 15000):
        return
    # Màn liên kết có thể hiện muộn trong lúc chờ form hồ sơ:
    # kiểm tra lại trước khi kết luận form không hiện.
    link = _handle_meta_account_link(page, email, allow_create_new)
    if link == "stop":
        raise RuntimeError(
            "Màn 'Continue with your Meta Account' hiện ra mà email "
            "không khớp email cần đăng nhập — dừng lại thay vì "
            "đăng nhập tài khoản cũ."
        )
    if link in ("continue", "create-new"):
        page.wait_for_timeout(1500)
        if _is_muse_chat_ui(page):
            _status(
                "Đã đăng nhập qua màn liên kết tài khoản Meta — "
                "tài khoản đã vào được Muse, bỏ qua các bước "
                "đăng nhập còn lại."
            )
            return "logged-in"
        if _wait_for_profile_form(page, 15000):
            return
    if _is_muse_chat_ui(page):
        # Đã vào thẳng giao diện Muse mà không qua form nào —
        # tài khoản đã đăng nhập sẵn, không cần điền hồ sơ.
        _status(
            "Đã đăng nhập qua màn liên kết tài khoản Meta — "
            "tài khoản đã vào được Muse, bỏ qua các bước "
            "đăng nhập còn lại."
        )
        return "logged-in"
    if not _code_form_present(page):
        raise RuntimeError(
            "Form nhập mã đã biến mất nhưng chưa nhận diện được "
            "form hồ sơ — dừng lại để tránh bấm nhầm Confirm của "
            "form hồ sơ khi chưa điền. Hãy chụp màn hình hiện tại "
            "gửi lại để bổ sung cách nhận diện."
        )
    confirm_button = page.get_by_role(
        "button", name="Confirm", exact=True
    )
    _click_when_ready(page, confirm_button, "Confirm")
    if not _wait_for_profile_form(page, 15000):
        raise RuntimeError(
            "Không thấy form hồ sơ sau khi xác nhận mã xác minh."
        )


def _vault_card_ids():
    """Id các thẻ trong kho, theo thứ tự kho. Danh mục nằm ở file
    vault.json (app chính quản lý) — đọc qua storage, chấp nhận
    cả định dạng cũ (list) lẫn mới (dict)."""
    try:
        return [entry["id"] for entry in storage._load_vault_index()]
    except Exception:
        return []


def _vault_active_card_id():
    """Id thẻ đang chọn tay trong kho ("" = tự động xoay)."""
    try:
        return storage._load_vault_active()
    except Exception:
        return ""


def _saved_card(card_id=None):
    """Thẻ dùng ở bước xác minh thẻ, theo thứ tự ưu tiên:
    1. thẻ kho có id truyền vào (--card của coordinator, là thẻ
       đã giữ chỗ cho tài khoản này);
    2. thẻ đang chọn tay trong kho (trường active);
    3. thẻ đầu tiên trong kho;
    4. thẻ đơn cũ — để helper chạy độc lập vẫn dùng được thẻ đã
       lưu trước khi có kho.
    Thẻ đọc từ file cards.json (xem storage); chưa chuyển sang
    file thì đọc dự phòng từ Credential Manager cũ. Trả về dict
    rỗng khi không có thẻ nào — bước thẻ chờ nhập tay. Không chữ
    số nào của thẻ được in ra log."""
    if card_id:
        card = storage._load_vault_card(card_id)
        if card:
            return card
    active = _vault_active_card_id()
    if active:
        card = storage._load_vault_card(active)
        if card:
            return card
    for vault_id in _vault_card_ids():
        card = storage._load_vault_card(vault_id)
        if card:
            return card
    return storage._load_card_from_keyring()


def _fill_card_form(page, card):
    """Điền thẻ đã lưu vào form "Confirm your age" rồi bấm Confirm.

    Không chữ số nào của thẻ được in ra log. Điền xong đọc lại số
    thẻ trong form để đối chiếu (form tự chèn khoảng trắng khi
    format); lệch là dừng, không bấm Confirm.
    """
    def digits(text):
        return re.sub(r"\D", "", str(text or ""))

    number = digits(card.get("number"))
    expiry_digits = digits(card.get("expiry"))
    expiry = (
        f"{expiry_digits[:2]}/{expiry_digits[2:]}"
        if len(expiry_digits) == 4
        else str(card.get("expiry", "")).strip()
    )
    cvv = digits(card.get("cvv"))
    zip_code = digits(card.get("zip")) or "10001"
    if not number or not expiry or not cvv:
        raise RuntimeError("Thẻ đã lưu thiếu thông tin.")
    _status("Đã tới bước thẻ — đang điền thẻ đã lưu...")
    for placeholder, value in (
        ("Card number", number),
        ("MM/YY", expiry),
        ("CVV", cvv),
        ("ZIP code", zip_code),
    ):
        field = page.get_by_placeholder(placeholder).first
        field.wait_for(state="visible", timeout=15000)
        field.click(timeout=5000)
        try:
            field.press("Control+a")
            field.press("Backspace")
        except Exception:
            pass
        field.fill("")
        field.fill(value)
        page.wait_for_timeout(250)
    entered = digits(
        page.get_by_placeholder("Card number").first.input_value()
    )
    if entered != number:
        field = page.get_by_placeholder("Card number").first
        try:
            field.type(number, delay=20)
        except Exception:
            field.fill(number)
        entered = digits(field.input_value())
    if entered != number:
        raise RuntimeError("Số thẻ trong form không khớp với thẻ đã lưu.")
    if not _click_card_submit(page):
        raise RuntimeError(
            "Đã nhập thẻ nhưng không bấm được nút để đi tiếp."
        )


def _in_muse_interface(page):
    """Đã vào giao diện Muse chưa (URL rời khỏi luồng đăng ký/xác minh)."""
    try:
        url = page.url.lower()
    except Exception:
        return False
    if "muse.ai" not in url:
        return False
    # muse.ai/access và /access/disclosure vẫn là cổng
    # (waitlist hoặc "A few things to know"), chưa phải
    # giao diện chat.
    if "/access" in url:
        return False
    return not any(
        part in url
        for part in (
            "verification",
            "signup",
            "sign-up",
            "checkpoint",
            "age-verification",
            "onboarding",
            "welcome",
        )
    )


def _disclosure_gate(page):
    """Màn "A few things to know" (muse.ai/access/disclosure)
    với nút Get started. Hiện sau bước thẻ. Chưa phải giao diện."""
    try:
        url = (page.url or "").lower()
    except Exception:
        url = ""
    if "/access/disclosure" in url:
        return True
    try:
        text = page.locator("body").inner_text(timeout=2000).lower()
    except Exception:
        return False
    return "a few things to know" in text


def _get_started_button(page):
    """Nút Get started còn hiện trên cổng disclosure.

    Nút này màu xanh khi trang chưa chuyển. Còn thấy nút là
    còn phải bấm — bấm một lần mà trang đứng yên thì nút xanh
    lại như cũ.
    """
    for name in ("Get started", "Bắt đầu"):
        target = None
        try:
            target = _first_visible(
                page.get_by_role("button", name=name, exact=True)
            )
        except Exception:
            target = None
        if target is None:
            try:
                target = _first_visible(
                    page.get_by_text(name, exact=True)
                )
            except Exception:
                target = None
        if target is not None:
            return target
    return None


def _click_get_started(page):
    """Bấm đúng giữa nút Get started xanh. Không bấm nút khác.

    Bấm theo vai trò đôi khi trúng chữ bên trong, nút nháy rồi
    xanh lại, trang không chuyển. Bấm bằng chuột vào giữa nút.
    """
    target = _get_started_button(page)
    if target is not None:
        try:
            target.scroll_into_view_if_needed(timeout=3000)
        except Exception:
            pass
        box = None
        try:
            box = target.bounding_box()
        except Exception:
            box = None
        if box and box.get("width", 0) > 20 and box.get("height", 0) > 10:
            try:
                page.mouse.click(
                    box["x"] + box["width"] / 2,
                    box["y"] + box["height"] / 2,
                )
                return True
            except Exception:
                pass
        try:
            target.click(timeout=5000, force=True)
            return True
        except Exception:
            pass
    try:
        clicked = bool(
            page.evaluate(
                """() => {
                    const norm = (value) =>
                        (value || "").replace(/\\s+/g, " ").trim();
                    const nodes = [...document.querySelectorAll(
                        'button, a, [role="button"], div, span'
                    )];
                    const hits = nodes.filter((node) => {
                        if (norm(node.innerText) !== "Get started") {
                            return false;
                        }
                        const r = node.getBoundingClientRect();
                        return r.width > 80 && r.height > 20;
                    });
                    if (!hits.length) return false;
                    hits.sort((a, b) => {
                        const ra = a.getBoundingClientRect();
                        const rb = b.getBoundingClientRect();
                        return (rb.width * rb.height) - (ra.width * ra.height);
                    });
                    hits[0].click();
                    return true;
                }"""
            )
        )
    except Exception:
        clicked = False
    return clicked


def _pass_disclosure_gate(page, timeout_seconds=90):
    """Ở trang 'A few things to know' thì bấm Get started cho tới khi qua.

    Một lần bấm thường không chuyển, nút xanh lại. Còn đúng trang
    này thì bấm lại. Hết giờ mà vẫn ở đó thì thôi, không coi là
    đã vào chat.
    """
    if not _disclosure_gate(page):
        return
    deadline = time.monotonic() + timeout_seconds
    clicks = 0
    while time.monotonic() < deadline:
        if page.is_closed():
            return
        if not _disclosure_gate(page):
            _status("Đã qua trang 'A few things to know'.")
            return
        if _click_get_started(page):
            clicks += 1
            if clicks == 1:
                _status("Đã bấm 'Get started' để vào Muse.")
            else:
                _status(
                    "Nút Get started vẫn xanh — bấm lại lần "
                    f"{clicks}."
                )
        else:
            _status(
                "Đang ở trang 'A few things to know' nhưng chưa "
                "bấm được nút Get started."
            )
        try:
            page.wait_for_timeout(2000)
        except Exception:
            return
    if _disclosure_gate(page):
        _status(
            "Vẫn đứng ở nút Get started sau nhiều lần bấm."
        )


def _accept_site_cookies(page):
    """Bấm chấp nhận cookie của trang web nếu hộp đó đang hiện.

    Sau bước thẻ, Muse có thể mở hộp "cookie" của chính trang
    (Allow all cookies / Accept cookies) trước khi phiên được
    ghi. Không bấm Decline. Không có hộp thì không bấm gì.
    """
    names = (
        "Allow all cookies",
        "Accept all cookies",
        "Accept cookies",
        "Allow cookies",
    )
    scopes = [page]
    try:
        for frame in page.frames:
            if frame not in scopes:
                scopes.append(frame)
    except Exception:
        pass
    for scope in scopes:
        for name in names:
            if not _click_named_button(scope, name):
                continue
            _status(f"Đã chấp nhận cookie của trang ({name}).")
            try:
                page.wait_for_timeout(600)
            except Exception:
                pass
            return True
    return False


def _confirm_final_step(page, timeout_seconds=30, email=None,
                        allow_create_new=False):
    """Bấm nút xác nhận cuối sau bước thẻ để vào giao diện Muse.

    Sau khi thẻ được chấp nhận, Muse.ai còn một màn hình nữa với
    nút "Get started" (đôi khi là Confirm/Continue) — bấm nút đó
    mới vào được giao diện. Nếu có nhiều màn hình nối nhau thì
    bấm tiếp (tối đa 3 lần). Đã ở trong giao diện rồi — hoặc hết
    giờ mà không thấy nút — thì thôi, bước lấy cookie vẫn chạy.
    Màn "Continue with your Meta Account" có thể hiện ở đây (sau
    bước thẻ) — kiểm tra TRƯỚC mỗi lần bấm: email trên thẻ phải
    khớp email cần đăng nhập mới bấm Continue; không khớp thì
    dừng lại (đăng nhập) hoặc bấm "Create new account" (đăng
    ký), TUYỆT ĐỐI không bấm Continue mù vào tài khoản cũ.
    """
    deadline = time.monotonic() + timeout_seconds
    clicks = 0
    last_click = None
    interface_since = None
    link_clicked = False
    while time.monotonic() < deadline:
        if page.is_closed():
            return
        _accept_site_cookies(page)
        _reject_facebook_proxy(page)
        _abort_if_region_or_try_again(page)
        if _disclosure_gate(page):
            # Trang "A few things to know" không nằm trong hạn 30
            # giây của bước này: bấm Get started cho tới khi rời
            # trang, kể cả khi lần bấm đầu nút xanh lại.
            _pass_disclosure_gate(page)
            if _disclosure_gate(page):
                return
            continue
        if link_clicked and _meta_account_link_screen(page) is not None:
            page.wait_for_timeout(1000)
            continue
        link = _handle_meta_account_link(page, email, allow_create_new)
        if link == "absent" and _email_login_form_visible(page):
            _status(
                "Đang ở form nhập email — không bấm Continue thêm."
            )
            return
        if link == "stop":
            raise RuntimeError(
                "Màn 'Continue with your Meta Account' hiện ra mà "
                "email không khớp email cần đăng nhập — dừng lại "
                "thay vì đăng nhập tài khoản cũ."
            )
        if link in ("continue", "create-new"):
            if link == "continue":
                link_clicked = True
            page.wait_for_timeout(1000)
            # Bấm Continue ở màn liên kết mà tài khoản đã đăng
            # nhập sẵn thì vào thẳng giao diện Muse — không còn
            # nút xác nhận cuối nào để bấm nữa. Không bấm lần
            # hai trên cùng thẻ: lần hai kéo về form đăng nhập.
            if _is_muse_chat_ui(page):
                return
            continue
        if clicks >= 1 and _in_muse_interface(page):
            # Đã bấm qua cổng và đã ở trong giao diện: phần còn
            # lại là giao diện thật, không bấm thêm gì nữa.
            return
        clicked = False
        for name in ("Get started", "Confirm", "Continue", "Bắt đầu"):
            button = page.get_by_role("button", name=name, exact=True)
            try:
                visible = (
                    button.count()
                    and button.first.is_visible()
                    and button.first.is_enabled()
                )
            except Exception:
                visible = False
            if not visible:
                # Phòng khi nút không khai role=button: dò theo chữ.
                try:
                    text_hit = page.get_by_text(name, exact=True)
                    if text_hit.count() and text_hit.first.is_visible():
                        button = text_hit
                        visible = True
                except Exception:
                    pass
            if not visible:
                continue
            url_before = page.url
            if last_click == (name, url_before):
                # Đã bấm đúng nút này ở đúng URL này mà nó vẫn còn
                # nguyên: đó là nút cố định của giao diện (checklist,
                # banner...), không phải cổng vào — dừng lại.
                return
            _click_when_ready(page, button, name)
            last_click = (name, url_before)
            clicks += 1
            clicked = True
            _status(
                f"Đã bấm nút '{name}' sau bước thẻ ({clicks}/3)."
            )
            break
        if clicks >= 3:
            return
        if not clicked:
            if _in_muse_interface(page):
                # URL giống giao diện chưa đủ tin — lúc chuyển
                # cảnh nó đổi trước khi màn hình cổng kịp hiện
                # (đã trượt thật ở tài khoản 2, 16:36). Chỉ dừng
                # khi thấy khung giao diện thật, hoặc URL đã yên
                # ở dạng giao diện suốt 12 giây mà cổng không hiện.
                if _app_shell_visible(page):
                    return
                if interface_since is None:
                    interface_since = time.monotonic()
                elif time.monotonic() - interface_since >= 12:
                    return
            else:
                interface_since = None
        page.wait_for_timeout(1200 if clicked else 1000)


def _wait_for_muse_interface(page, timeout_seconds=30):
    """Chờ URL rời khỏi luồng xác minh rồi thêm một nhịp ổn định."""
    deadline = time.monotonic() + timeout_seconds
    while time.monotonic() < deadline:
        if page.is_closed():
            return
        _abort_if_region_or_try_again(page)
        if _in_muse_interface(page):
            break
        page.wait_for_timeout(1000)
    page.wait_for_timeout(1500)


def _app_shell_visible(page):
    """Khung giao diện đã dựng chưa: nút Mời hiện hoặc thanh trái có nút.

    Chỉ nhìn URL thì không đủ tin: lúc chuyển cảnh, URL đã là
    trang chủ trong khi màn hình cổng Get started còn chưa kịp
    hiện — phải thấy bằng chứng của giao diện thật mới tin.
    """
    # Giao diện trong trình duyệt của tool là tiếng Anh (nút
    # "Invite"), trên máy người dùng là tiếng Việt (nút "Mời"):
    # dò cả hai.
    for name in ("Mời", "Invite"):
        invite = page.get_by_role("button", name=name, exact=False)
        try:
            if invite.count() and invite.first.is_visible():
                return True
        except Exception:
            pass
    try:
        return bool(
            page.evaluate(
                """() => [...document.querySelectorAll('button')]
                    .some((el) => {
                        const r = el.getBoundingClientRect();
                        return (
                            r.width > 0 &&
                            r.width <= 90 &&
                            r.left < 90 &&
                            r.bottom > window.innerHeight - 100
                        );
                    })"""
            )
        )
    except Exception:
        return False


def _is_muse_chat_ui(page):
    """Đã vào giao diện chat Muse chưa — tín hiệu chắc chắn hơn
    _app_shell_visible một mình: URL đã rời khỏi luồng đăng ký /
    xác minh VÀ khung chat đã dựng (ô nhập "Ask Meta AI
    anything..." hoặc nút Mời / thanh trái). Nút Mời có thể
    không hiện với tài khoản này (đó là cái làm bước up ảnh sau
    thẻ không nhận ra đã vào Muse — 2026-11-14), nên ô chat là
    tín hiệu chính. Ô chat một mình không đủ tin (trang chưa
    đăng nhập cũng có nó) nên phải kèm URL giao diện. Dùng để
    quyết định bỏ qua bước up ảnh sau thẻ: đã vào giao diện
    chat thì KHÔNG up ảnh nữa."""
    try:
        if not _in_muse_interface(page):
            return False
    except Exception:
        return False
    try:
        composer = page.get_by_placeholder(
            re.compile(r"ask meta ai", re.I)
        )
        if composer.count() and composer.first.is_visible():
            return True
    except Exception:
        pass
    try:
        return bool(_app_shell_visible(page))
    except Exception:
        return False


def _wait_for_app_shell(page, timeout_seconds=20):
    """Chờ khung giao diện Muse dựng xong (nút Mời hoặc thanh trái).

    URL đổi sang giao diện trước khi các nút bấm sẵn sàng — qua
    proxy chậm, quy đổi/lấy mã chạy ngay lúc này sẽ trượt hết.
    Thấy nút Mời ở góc phải trên, hoặc thanh icon bên trái đã
    dựng, thì mới coi là sẵn sàng; hết giờ vẫn đi tiếp.
    """
    deadline = time.monotonic() + timeout_seconds
    while time.monotonic() < deadline:
        if page.is_closed():
            return
        if _app_shell_visible(page):
            return
        page.wait_for_timeout(800)


_ACCOUNT_EMAIL_RE = re.compile(
    r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"
)


def _logged_in_account_email(page):
    """Email tài khoản đang đăng nhập, đọc từ menu tài khoản trên
    giao diện Muse (bấm nút avatar ở cuối thanh trái rồi đọc
    email trong menu hiện ra). Trả None khi không đọc được —
    không bao giờ ném lỗi, vì giao diện có thể không hiện email.
    Chỉ đọc trong menu (không quét toàn trang — nội dung chat
    có thể chứa email lạ, không phải email tài khoản)."""
    try:
        clicked = False
        try:
            menu_button = page.get_by_role(
                "button",
                name=re.compile("account|profile|tài khoản|hồ sơ", re.I),
            )
            if menu_button.count() and menu_button.first.is_visible():
                menu_button.first.click(timeout=5000)
                clicked = True
        except Exception:
            clicked = False
        if not clicked:
            # Nút avatar ở góc dưới trái của thanh bên (hình học
            # như _app_shell_visible): bấm trực tiếp bằng JS.
            try:
                clicked = bool(
                    page.evaluate(
                        """() => {
                            const btns = [...document.querySelectorAll('button')];
                            const el = btns.find((b) => {
                                const r = b.getBoundingClientRect();
                                return r.width > 0 && r.width <= 90
                                    && r.left < 90
                                    && r.bottom > window.innerHeight - 100;
                            });
                            if (el) { el.click(); return true; }
                            return false;
                        }"""
                    )
                )
            except Exception:
                clicked = False
        if not clicked:
            return None
        page.wait_for_timeout(1500)
        try:
            menu_text = ""
            for selector in (
                '[role="menu"]',
                '[role="dialog"]',
                '[class*="menu"]',
                '[class*="popover"]',
                '[class*="dropdown"]',
            ):
                try:
                    elements = page.locator(selector)
                    for index in range(elements.count()):
                        try:
                            text = elements.nth(index).inner_text(
                                timeout=1000
                            )
                        except Exception:
                            continue
                        if text:
                            menu_text += "\n" + text
                except Exception:
                    continue
            found = _ACCOUNT_EMAIL_RE.findall(menu_text or "")
            return found[0] if found else None
        finally:
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
            # Menu có thể đã điều hướng khỏi giao diện (bấm nhầm):
            # về lại trang chính của Muse khi phiên đã có sẵn.
            try:
                if not _in_muse_interface(page):
                    page.goto(
                        SIGNUP_URL,
                        wait_until="domcontentloaded",
                        timeout=PAGE_TIMEOUT_MS,
                    )
                    _wait_for_app_shell(page)
            except Exception:
                pass
    except Exception:
        return None


def _verify_muse_account(page, email):
    """Kiểm tra tài khoản đang đăng nhập có đúng email cần đăng
    nhập không — trước khi lấy mã mời + cookie và báo thành công.
    Tìm thấy email khác → đăng xuất + xoá phiên rồi lỗi rõ (tài
    khoản không được lưu, lượt sau chạy lại với phiên sạch).
    Không đọc được email nào → chỉ cảnh báo, vẫn tiếp tục (không
    chặn lượt chạy chỉ vì giao diện không hiện email). Không bao
    giờ in email tìm thấy ra log."""
    found = _logged_in_account_email(page)
    if found is None:
        _status(
            "Không đọc được email tài khoản đang đăng nhập trên "
            "giao diện — tiếp tục mà không xác minh."
        )
        return
    if found.strip().lower() == (email or "").strip().lower():
        _status(
            "Đã xác minh tài khoản đang đăng nhập khớp email cần "
            "đăng nhập."
        )
        return
    _logout_and_clear_session(page)
    raise RuntimeError(
        "Tài khoản đang đăng nhập không khớp với email cần đăng "
        "nhập — đã đăng xuất và xoá phiên; tài khoản không được "
        "lưu, lượt sau sẽ đăng nhập lại với phiên sạch."
    )


def _photo_after_card_decision(page):
    """Quyết định bước up ảnh sau bước thẻ:
    - "skip": đã vào được giao diện chat Muse (URL giao diện +
      ô chat / khung giao diện — xem _is_muse_chat_ui) → khỏi
      up ảnh.
    - "photo": đang ở trang up ảnh XÁC MINH (ô file trong bối
      cảnh xác minh / tiêu đề "Upload a verification selfie" /
      "Upload image" đang hiện — xem _meta_selfie_page_visible)
      → làm bước ảnh.
    - "none": chưa vào Muse mà cũng không có trang ảnh → không
      có bước ảnh ở đây, để _confirm_final_step xử lý tiếp.
    Ô file đính kèm của khung chat KHÔNG được tính là trang ảnh
    (đó là cái làm tool up nhầm ảnh vào khung chat — 2026-11-14).
    Không bao giờ ném lỗi (quyết định sai còn hơn chết luồng)."""
    try:
        if _is_muse_chat_ui(page):
            return "skip"
    except Exception:
        pass
    try:
        if _meta_selfie_page_visible(page):
            return "photo"
    except Exception:
        pass
    return "none"


def _handle_photo_after_card(page, timeout_seconds=180, settle_seconds=10):
    """Bước up ảnh SAU bước nhập thẻ, có điều kiện (sư huynh dặn
    2026-11-13: bước up ảnh nằm sau phần nhập thẻ, vào được Muse
    rồi thì khỏi up).

    - Đã vào được Muse → bỏ qua bước ảnh, ghi log rõ, đi tiếp
      tới các bước mã (quy đổi mã mời, lấy mã).
    - Muse vẫn đòi xác minh bằng ảnh (hiện prompt up ảnh) → up
      file selfie đã lưu ở tab Meta (hoặc chờ up tay nếu chưa có
      file), rồi bấm Continue/Confirm/Submit.
    - Không có prompt ảnh mà vẫn chưa vào được → trả về ngay để
      _confirm_final_step xử lý tiếp (không kẹt ở đây).
    Trả về "skipped" / "photo-done" / "none" / "timeout" /
    "closed". Không bao giờ ném lỗi."""
    deadline = time.monotonic() + timeout_seconds
    started = time.monotonic()
    selfie_path = _load_selfie_path()
    uploaded = False
    saw_photo = False
    warned = False
    while time.monotonic() < deadline:
        if page.is_closed():
            return "closed"
        if _disclosure_gate(page):
            return "none"
        decision = _photo_after_card_decision(page)
        if decision == "skip":
            if saw_photo:
                _status("Đã qua bước up ảnh sau thẻ, đã vào được Muse.")
                return "photo-done"
            _status("Đã vào được Muse, bỏ qua bước up ảnh.")
            return "skipped"
        if decision == "photo":
            saw_photo = True
            if not uploaded and selfie_path is not None:
                ok, reason = _meta_upload_selfie(page, selfie_path)
                if ok:
                    uploaded = True
                    _status("Đã up ảnh selfie cho bước xác minh sau thẻ.")
                else:
                    _status(
                        "Up ảnh selfie chưa được "
                        f"({reason}) — thử lại ở lần sau, hoặc up "
                        "tay trong trình duyệt."
                    )
            elif selfie_path is None and not warned:
                _status(
                    "Muse bắt up ảnh mà chưa có file selfie đã lưu "
                    "(ô Ảnh selfie ở tab Meta) — up tay trong cửa "
                    "sổ Chromium."
                )
                warned = True
            # Chỉ bấm nút xác nhận khi VẪN còn ở trang up ảnh xác
            # minh — trang đã chuyển (ví dụ sang giao diện chat
            # Muse) thì không bấm gì nữa, để vòng lặp quyết định
            # lại; bấm mù ở đây có thể gửi nhầm ảnh vào khung chat.
            if _meta_selfie_page_visible(page):
                clicked = _meta_click_button(
                    page, ("Continue", "Confirm", "Submit")
                )
                if clicked:
                    _status(f"Đã bấm {clicked} sau khi up ảnh.")
            page.wait_for_timeout(2000)
            continue
        # "none": chưa vào Muse, không có trang ảnh. Nếu đã hiện
        # nút xác nhận cuối (Get started/Confirm/Continue) thì
        # không phải trang ảnh — trả về ngay để _confirm_final_step
        # bấm nút đó, khỏi chờ hết nhịp. Còn không thì chờ thêm
        # một nhịp ngắn cho trang chuyển cảnh rồi kết luận (tránh
        # bỏ lỡ trang ảnh vừa hiện sau bước thẻ); quá nhịp thì
        # trả về, không kẹt.
        for name in ("Get started", "Confirm", "Continue", "Bắt đầu"):
            try:
                button = page.get_by_role("button", name=name, exact=True)
                if (
                    button.count()
                    and button.first.is_visible()
                    and button.first.is_enabled()
                ):
                    return "none"
            except Exception:
                pass
        if time.monotonic() - started >= settle_seconds:
            return "none"
        page.wait_for_timeout(1000)
    _status(
        "Hết giờ chờ bước up ảnh sau thẻ mà chưa vào được Muse "
        "— đi tiếp tới các bước sau, không kẹt ở đây."
    )
    return "timeout"


def _ensure_clean_login_session(page):
    """Bắt đầu mỗi tài khoản từ phiên sạch: xoá cookie + bộ nhớ
    trang (localStorage/sessionStorage) để phiên của tài khoản
    trước không lọt vào lượt đăng nhập này. Không bao giờ ném
    lỗi — dọn được bao nhiêu thì dọn, context vốn đã mới. Ghi
    log số cookie còn lại sau khi dọn (phải là 0) để thấy rõ
    trình duyệt đã sạch."""
    try:
        page.context.clear_cookies()
    except Exception:
        pass
    try:
        page.evaluate(
            "() => { try { localStorage.clear(); } catch (e) {} "
            "try { sessionStorage.clear(); } catch (e) {} }"
        )
    except Exception:
        pass
    try:
        remaining = page.context.cookies()
    except Exception:
        remaining = None
    if remaining is not None:
        _status(
            "Đã làm sạch phiên đăng nhập — trình duyệt sạch "
            f"({len(remaining)} cookie còn lại)."
        )
    else:
        _status("Đã làm sạch phiên đăng nhập (cookie + bộ nhớ trang).")


def _open_clean_page(browser):
    """Mở một trang trong context trình duyệt SẠCH hoàn toàn.

    Sư huynh dặn 2026-11-14: mỗi lần mở trình duyệt phải là
    trình duyệt sạch mặc dù cùng proxy, xoá hết cookie. Proxy
    chỉ đổi IP thoát — còn trình duyệt thì luôn mới: tạo context
    mới tường minh (không cookie, không localStorage /
    sessionStorage, không phiên đăng nhập nào từ tài khoản
    trước), rồi xoá cookie một lần nữa và ghi log rõ. Mọi luồng
    (đăng ký, đăng nhập Muse, đăng ký Meta) đều mở trình duyệt
    qua hàm này — không có đường nào bỏ qua bước dọn sạch.
    Trả về (context, page)."""
    context = browser.new_context()
    page = context.new_page()
    _ensure_clean_login_session(page)
    return context, page


def _logout_and_clear_session(page):
    """Đăng xuất + xoá phiên khi phát hiện đăng nhập nhầm tài
    khoản. Thử bấm Log out nếu thấy nút, rồi xoá cookie + bộ
    nhớ trang. Không bao giờ ném lỗi."""
    try:
        button = page.get_by_role(
            "button",
            name=re.compile("log ?out|sign ?out|đăng xuất", re.I),
        )
        if button.count() and button.first.is_visible():
            button.first.click(timeout=5000)
            page.wait_for_timeout(2000)
    except Exception:
        pass
    try:
        page.context.clear_cookies()
    except Exception:
        pass
    try:
        page.evaluate(
            "() => { try { localStorage.clear(); } catch (e) {} "
            "try { sessionStorage.clear(); } catch (e) {} }"
        )
    except Exception:
        pass
    _status("Đã đăng xuất và xoá phiên của tài khoản đăng nhập nhầm.")


def _session_cookie_header(page):
    """Cookie phiên đăng nhập, dạng chuỗi "name=value; name=value".

    Đúng định dạng Cookie header như trình duyệt hiển thị — dán
    thẳng vào cookie editor hay HTTP client là dùng được. Chỉ
    lấy cookie thuộc muse.ai / meta.com / facebook.com (phiên
    đăng nhập Meta rải trên cả ba). Dòng SESSION_COOKIE được
    ứng dụng chính chặn lại để ghi vào sheet — không hiển thị
    trong log.
    """
    try:
        cookies = page.context.cookies()
    except Exception:
        return ""
    parts = []
    for cookie in cookies:
        domain = cookie.get("domain") or ""
        if not any(
            host in domain
            for host in ("muse.ai", "meta.com", "facebook.com")
        ):
            continue
        name = cookie.get("name") or ""
        if name:
            parts.append(f"{name}={cookie.get('value') or ''}")
    return "; ".join(parts)


def _cookie_has_hatch_sess(header):
    """Chuỗi cookie đã có phiên đăng nhập Muse chưa.

    hatch_sess là cookie phiên chính. hatch_native_auth_* và
    cookie Facebook có từ lúc còn form đăng nhập, trước khi
    Muse cấp phiên — chuỗi thiếu hatch_sess không chạy được job.
    """
    return bool(
        re.search(r"(?:^|;\s*)hatch_sess=", header or "")
    )


def _hatch_session_cookie(page):
    """Cookie phiên chỉ khi đã đăng nhập xong (có hatch_sess).

    Dạng đúng, giống header Cookie của một request muse.ai sau
    khi đã vào chat: "tên=giá trị; tên=giá trị", trong đó có
    hatch_sess=... cùng các cookie còn lại (datr, hatch_native_auth_*,
    theme, ...). Thiếu hatch_sess thì trả chuỗi rỗng.
    """
    header = _session_cookie_header(page)
    if _cookie_has_hatch_sess(header):
        return header
    return ""


def _relogin_chat_ready(page):
    """Đã vào chat và cookie đã có hatch_sess.

    Trang chủ lúc chưa đăng nhập cũng có ô chat, nên ô chat một
    mình không đủ. Form "Log in or create an account" còn hiện
    thì chắc chắn chưa xong. Cookie lúc đó chỉ có
    hatch_native_auth_* và cookie Facebook.
    """
    try:
        if _email_login_form_visible(page):
            return False
    except Exception:
        return False
    try:
        if not _is_muse_chat_ui(page):
            return False
    except Exception:
        return False
    return bool(_hatch_session_cookie(page))


def _load_redeem_code():
    """Mã mời cần quy đổi cho tài khoản này (app chính ghi redeem.txt).

    Đó là mã mời của tài khoản trước trong chuỗi. File trống hoặc
    không có = không cần quy đổi (tài khoản đầu chuỗi).
    """
    try:
        text = (
            paths.data_file(f"redeem{LANE_SUFFIX}.txt")
            .read_text(encoding="utf-8")
        )
    except OSError:
        return ""
    code = text.strip().upper()
    return code if re.fullmatch(r"[A-Z0-9]{6}", code) else ""


REDEEM_ROW_TEXTS = (
    "Quy đổi mã lời mời",
    "Redeem invite code",
    "Redeem an invite code",
    "Redeem invitation code",
    "Redeem a code",
)


def _settings_open(page):
    """Cài đặt đã mở chưa — mục quy đổi nằm ngay tab Chung/General."""
    for text in REDEEM_ROW_TEXTS:
        probe = page.get_by_text(text, exact=False)
        try:
            if probe.count():
                return True
        except Exception:
            pass
    return False


def _open_settings(page):
    """Mở Cài đặt: phím tắt Ctrl+, trước, menu góc trái dưới sau.

    Menu của Muse ghi rõ Cài đặt = Ctrl+, — và theo người
    dùng, bấm chuột mở Cài đặt không ăn, phím tắt mới là đường
    chính. Hai việc trước khi bấm phím: giành focus cho trang
    (focus đang nằm ở ô nhập thì phím tắt rơi vào hư không),
    và thử cả hai dạng tên phím. Sau mỗi lần bấm đều chờ xác
    nhận Cài đặt đã mở thật mới đi tiếp.
    """
    try:
        page.mouse.click(200, 200)
        page.wait_for_timeout(300)
    except Exception:
        pass
    for keys in ("Control+,", "Control+Comma"):
        try:
            page.keyboard.press(keys)
        except Exception:
            pass
        deadline = time.monotonic() + 3
        while time.monotonic() < deadline:
            if page.is_closed():
                return False
            if _settings_open(page):
                return True
            page.wait_for_timeout(500)
    for name in ("Cài đặt", "Settings"):
        item = page.get_by_text(name, exact=True)
        try:
            if item.count() and item.first.is_visible():
                item.first.click(timeout=5000)
                return True
        except Exception:
            pass
    try:
        opened = page.evaluate(
            """() => {
                const els = [
                    ...document.querySelectorAll(
                        'button, [role="button"], a'
                    ),
                ];
                const cands = els.filter((el) => {
                    const r = el.getBoundingClientRect();
                    return (
                        r.width > 0 &&
                        r.width <= 90 &&
                        r.left < 90 &&
                        r.bottom > window.innerHeight - 100
                    );
                });
                if (!cands.length) return false;
                cands.sort(
                    (a, b) =>
                        b.getBoundingClientRect().bottom -
                        a.getBoundingClientRect().bottom
                );
                cands[0].click();
                return true;
            }"""
        )
    except Exception:
        opened = False
    if not opened:
        return False
    # Menu trượt lên cũng có thể chậm: chờ mục Cài đặt xuất hiện.
    deadline = time.monotonic() + 8
    while time.monotonic() < deadline:
        if page.is_closed():
            return False
        for name in ("Cài đặt", "Settings"):
            item = page.get_by_text(name, exact=True)
            try:
                if item.count() and item.first.is_visible():
                    item.first.click(timeout=5000)
                    return True
            except Exception:
                pass
        page.wait_for_timeout(600)
    return False


def _dialog_scope(page):
    """Phạm vi hộp thoại đang mở, để không đụng trang phía sau.

    Mọi thao tác với ô nhập mã và nút xác nhận phải giới hạn
    trong hộp thoại: trang phía sau vẫn còn khung chat và các
    nút khác — điền/tìm ở phạm vi toàn trang là mã có thể bị
    gõ nhầm vào khung chat. Không có phần tử dialog (hoặc đối
    tượng trang không hỗ trợ truy vấn lồng nhau) thì dùng cả
    trang như cũ.
    """
    try:
        dialogs = page.locator('[role="dialog"]')
        if dialogs.count() >= 1:
            scope = dialogs.first
            scope.locator("input")
            return scope
    except Exception:
        pass
    return page


def _redeem_dialog_present(page):
    """Hộp thoại nhập mã đã mở chưa.

    Trong phạm vi hộp thoại phải có cùng lúc: tiêu đề quy đổi
    (khớp một phần — Anh/Việt đều được), ít nhất một ô nhập,
    và nút xác nhận. Mục quy đổi trong Cài đặt chỉ có chữ,
    không có ô nhập lẫn nút xác nhận, nên không bị nhận nhầm.
    """
    scope = _dialog_scope(page)
    try:
        heading_found = False
        for title in (
            "Quy đổi mã",
            "Redeem invite code",
            "Redeem a code",
            "Redeem code",
        ):
            heading = scope.get_by_text(title, exact=False)
            if heading.count() and heading.first.is_visible():
                heading_found = True
                break
        if not heading_found:
            return False
        if scope.locator("input:visible").count() < 1:
            return False
        for name in ("Xác nhận", "Confirm", "Redeem"):
            button = scope.get_by_role(
                "button", name=name, exact=True
            )
            if button.count() and button.first.is_visible():
                return True
        return False
    except Exception:
        return False


def _fill_redeem_code(page, code):
    """Điền mã 6 ký tự vào hộp thoại quy đổi, có đọc lại kiểm chứng.

    Lần lượt thử: điền từng ô (6 ô riêng) → gõ phím như người
    dùng (bấm ô đầu rồi gõ, các ô tự nhảy) → điền một ô duy nhất
    chứa cả mã. Cách nào cho tổng số ký tự đọc lại đúng bằng độ
    dài mã thì coi như xong.
    """
    boxes = _dialog_scope(page).locator("input:visible")
    try:
        count = boxes.count()
    except Exception:
        return False
    if count == 0:
        return False

    def total_filled():
        try:
            return sum(
                len(boxes.nth(index).input_value() or "")
                for index in range(boxes.count())
            )
        except Exception:
            return -1

    if count == len(code) and count > 1:
        try:
            for index, char in enumerate(code):
                boxes.nth(index).fill(char)
        except Exception:
            pass
        if total_filled() == len(code):
            return True
    try:
        boxes.first.click(timeout=5000)
        page.keyboard.type(code, delay=80)
    except Exception:
        pass
    if total_filled() == len(code):
        return True
    if count == 1:
        try:
            boxes.first.fill(code)
        except Exception:
            pass
        return total_filled() == len(code)
    return False


def _close_settings(page):
    try:
        page.keyboard.press("Escape")
        page.wait_for_timeout(400)
        page.keyboard.press("Escape")
        page.wait_for_timeout(400)
    except Exception:
        pass


def _redeem_invite_code(page, code):
    """Quy đổi mã mời của tài khoản trước trong Cài đặt.

    Luồng đúng theo giao diện: menu góc trái dưới → Cài đặt →
    "Quy đổi mã lời mời" → điền 6 ô mã → Xác nhận. Trả True khi
    hộp thoại quy đổi đóng lại. Lỗi ở bất kỳ bước nào thì False —
    tài khoản vẫn tính là tạo thành công.
    """
    try:
        if not _open_settings(page):
            _status("Quy đổi mã: không mở được Cài đặt.")
            return False
        # Hàng quy đổi nằm khá sâu trong Cài đặt và hiện hơi
        # muộn (trang nạp chậm): dò theo sự tồn tại tới 20 giây
        # (không đòi hỏi đã nhìn thấy), bấm thì Playwright tự
        # cuộn tới.
        row = None
        deadline = time.monotonic() + 20
        while row is None and time.monotonic() < deadline:
            if page.is_closed():
                return False
            for text in REDEEM_ROW_TEXTS:
                candidate = page.get_by_text(text, exact=False)
                try:
                    if candidate.count():
                        row = candidate.first
                        break
                except Exception:
                    pass
            if row is None:
                page.wait_for_timeout(600)
        if row is None:
            _status(
                "Quy đổi mã: không thấy mục quy đổi mã trong Cài đặt."
            )
            return False
        row.scroll_into_view_if_needed(timeout=5000)
        row.click(timeout=5000)
        deadline = time.monotonic() + 15
        while not _redeem_dialog_present(page):
            if page.is_closed() or time.monotonic() >= deadline:
                _status(
                    "Quy đổi mã: bấm mục quy đổi nhưng hộp thoại "
                    "không mở."
                )
                return False
            page.wait_for_timeout(500)
        if not _fill_redeem_code(page, code):
            _status("Quy đổi mã: không điền được mã vào hộp thoại.")
            return False
        scope = _dialog_scope(page)
        button = None
        for name in ("Xác nhận", "Confirm", "Redeem"):
            candidate = scope.get_by_role(
                "button", name=name, exact=True
            )
            try:
                if candidate.count() and candidate.first.is_visible():
                    button = candidate.first
                    break
            except Exception:
                pass
        if button is None:
            _status("Quy đổi mã: không thấy nút Xác nhận.")
            return False
        deadline = time.monotonic() + 10
        while not button.is_enabled():
            if time.monotonic() >= deadline:
                _status(
                    "Quy đổi mã: nút Xác nhận không sáng lên "
                    "(mã chưa đủ 6 ký tự?)."
                )
                return False
            page.wait_for_timeout(300)
        _click_when_ready(page, button, "Xác nhận")
        deadline = time.monotonic() + 15
        while _redeem_dialog_present(page):
            if page.is_closed():
                return True
            if time.monotonic() >= deadline:
                _status(
                    "Quy đổi mã: đã bấm Xác nhận nhưng hộp thoại "
                    "không đóng — mã có thể sai hoặc mạng chậm."
                )
                return False
            page.wait_for_timeout(500)
        return True
    except Exception:
        return False
    finally:
        _close_settings(page)


_HARVEST_CODE_JS = """() => {
    const panels = [
        ...document.querySelectorAll(
            'div, section, aside, [role="dialog"]'
        ),
    ].filter((el) => {
        const r = el.getBoundingClientRect();
        return (
            r.width > 0 &&
            /Mời bạn bè|Invite friends/.test(el.textContent || '')
        );
    });
    if (!panels.length) return '';
    panels.sort(
        (a, b) =>
            (a.textContent || '').length - (b.textContent || '').length
    );
    const panel = panels[0];
    for (const el of panel.querySelectorAll('*')) {
        if (
            el.tagName === 'INPUT' &&
            /^[A-Z0-9]{6}$/.test((el.value || '').trim())
        ) {
            return el.value.trim();
        }
        if (el.childElementCount === 0) {
            const t = (el.textContent || '').trim();
            if (/^[A-Z0-9]{6}$/.test(t)) return t;
        }
    }
    const stripped = (s) => (s || '').replace(/\\s+/g, '');
    for (const el of panel.querySelectorAll('*')) {
        if (
            el.childElementCount <= 8 &&
            /^[A-Z0-9]{6}$/.test(stripped(el.textContent))
        ) {
            return stripped(el.textContent);
        }
    }
    const m = (panel.textContent || '').match(/[A-Z0-9]{6}/);
    return m ? m[0] : '';
}"""


def _read_clipboard(page):
    try:
        page.context.grant_permissions(
            ["clipboard-read", "clipboard-write"],
            origin="https://muse.ai",
        )
    except Exception:
        pass
    try:
        return (
            page.evaluate(
                "() => navigator.clipboard.readText().catch(() => '')"
            )
            or ""
        )
    except Exception:
        return ""


def _invite_code_from_text(text):
    """Bóc mã mời 6 ký tự (chữ hoa/số) khỏi một đoạn text hoặc URL."""
    if not text:
        return ""
    text = text.strip()
    if re.fullmatch(r"[A-Z0-9]{6}", text):
        return text
    # Mẫu tin chia sẻ của Muse có sẵn nhãn: "Mã: ATGXDX
    # https://muse.ai/join" — bám nhãn là chắc chắn nhất.
    anchored = re.search(
        r"(?:Mã|Code)\s*:\s*([A-Z0-9]{6})", text, re.IGNORECASE
    )
    if anchored:
        return anchored.group(1).upper()
    match = re.search(r"(?<![A-Za-z0-9])[A-Z0-9]{6}(?![A-Za-z0-9])", text)
    return match.group(0) if match else ""


def _harvest_via_copy_link(page):
    """Bấm "Copy referral link" rồi bóc mã khỏi nội dung vừa copy.

    Đường lấy mã chính — nhưng chỉ sau khi đã cào lớp phủ
    "Scratch to reveal" (chưa cào thì copy không ra mã). Nội
    dung copy chứa mã trong tin chia sẻ "Mã: XXXXXX" hoặc
    trong link. Panel mở chậm nên chờ nút copy xuất hiện tới
    10 giây thay vì thử đúng một lần.
    """
    deadline = time.monotonic() + 10
    while time.monotonic() < deadline:
        if page.is_closed():
            return ""
        for name in (
            "Sao chép liên kết giới thiệu",
            "Copy referral link",
            "Sao chép",
            "Copy link",
        ):
            button = page.get_by_role("button", name=name, exact=False)
            try:
                if button.count() and button.first.is_visible():
                    button.first.click(timeout=5000)
                    page.wait_for_timeout(700)
                    return _invite_code_from_text(
                        _read_clipboard(page)
                    )
            except Exception:
                pass
        page.wait_for_timeout(700)
    return ""


_SCRATCH_RECT_JS = """() => {
    const rectOf = (el) => {
        const r = el.getBoundingClientRect();
        return {x: r.x, y: r.y, width: r.width, height: r.height};
    };
    const isCode = (s) => /^[A-Z0-9]{6}$/.test((s || '').trim());
    // 1. Theo cau truc, khong theo ngon ngu: canvas nam cung
    // container voi span mang ma (title == chu hien thi).
    for (const el of document.querySelectorAll('[title]')) {
        const t = (el.getAttribute('title') || '').trim();
        if (!isCode(t)) continue;
        let node = el;
        for (let i = 0; i < 4 && node; i++) {
            const c = node.querySelector
                ? node.querySelector('canvas')
                : null;
            if (c) {
                const r = c.getBoundingClientRect();
                if (r.width > 0) return rectOf(c);
            }
            node = node.parentElement;
        }
    }
    // 2. Canvas dong vai tro nut trong panel Moi (role=button,
    // phu kin thanh ma) — dung cau truc HTML that nguoi dung gui.
    for (const c of document.querySelectorAll('canvas[role="button"]')) {
        const r = c.getBoundingClientRect();
        if (r.width > 0 && r.height >= 8) return rectOf(c);
    }
    // 3. Theo aria-label (ban b2338133) — nhan tieng Anh co the
    // khac tieng Viet nen chi la duong du phong.
    for (const c of document.querySelectorAll('canvas')) {
        if (
            /mã lời mời|invite code/i.test(
                c.getAttribute('aria-label') || ''
            )
        ) {
            const r = c.getBoundingClientRect();
            if (r.width > 0) return rectOf(c);
        }
    }
    const hits = [
        ...document.querySelectorAll(
            'div, span, button, canvas, section'
        ),
    ].filter((el) => {
        const r = el.getBoundingClientRect();
        return (
            r.width >= 40 &&
            r.height >= 8 &&
            /scratch to reveal|cào để/i.test(el.textContent || '')
        );
    });
    if (!hits.length) return null;
    const rectOfEl = (el) => el.getBoundingClientRect();
    // O cao that la mot thanh ngang (rong 150-650, cao 24-90);
    // phan tu khop nho nhat chi la mau chu ben trong — cao
    // dung mau chu thi phu khong du dien tich, ma khong hien.
    const bars = hits.filter((el) => {
        const r = rectOfEl(el);
        return r.width >= 150 && r.width <= 650 &&
            r.height >= 24 && r.height <= 90;
    });
    const pool = bars.length ? bars : hits;
    pool.sort((a, b) => {
        const ra = rectOfEl(a);
        const rb = rectOfEl(b);
        return bars.length
            ? rb.width * rb.height - ra.width * ra.height
            : ra.width * ra.height - rb.width * rb.height;
    });
    const r = rectOfEl(pool[0]);
    return {x: r.x, y: r.y, width: r.width, height: r.height};
}
"""


def _paint_slow(page, x_from, x_to, y):
    """Quét chuột CHẬM từ x_from tới x_to trên hàng y.

    Trang xử lý vị trí chuột theo từng khung hình (~60fps):
    quét nhanh là giữa hai khung hình chuột nhảy cả trăm px,
    cọ chỉ chấm được vài điểm rời — nhìn như tô mà lớp phủ
    gần như nguyên vẹn. Mỗi đoạn ~10px nghỉ ~15ms thì khung
    nào cũng bắt được điểm tô, như tay người tô thật.
    """
    distance = abs(x_to - x_from)
    steps = max(1, int(distance // 10))
    for index in range(1, steps + 1):
        page.mouse.move(x_from + (x_to - x_from) * index / steps, y)
        page.wait_for_timeout(15)


def _paint_reveal(page, box):
    """Một lượt tô mở lớp phủ "Scratch to reveal".

    Đưa chuột vào ô, con trỏ đổi thành hình tròn như một cây
    cọ; nhấn giữ rồi TÔ phủ kín cả ô — ngang từng hàng chậm
    rãi, rồi dọc từng cột phủ chéo. Lớp phủ bị xoá ở nơi cọ
    quét qua; tô đủ thì mã mời hiện ra và nút Copy referral
    link chuyển xanh, bấm được.
    """
    try:
        left = box["x"] + 4
        right = box["x"] + box["width"] - 4
        top = box["y"] + 4
        bottom = box["y"] + box["height"] - 4
        # Đưa chuột vào giữa ô trước để con trỏ cọ xuất hiện.
        page.mouse.move((left + right) / 2, (top + bottom) / 2)
        page.wait_for_timeout(400)
        page.mouse.down()
        page.wait_for_timeout(200)
        rows = max(4, int((bottom - top) // 6) + 1)
        for index in range(rows):
            if rows > 1:
                y = top + (bottom - top) * index / (rows - 1)
            else:
                y = (top + bottom) / 2
            if index % 2 == 0:
                page.mouse.move(left, y)
                _paint_slow(page, left, right, y)
            else:
                page.mouse.move(right, y)
                _paint_slow(page, right, left, y)
        # Phủ chéo bằng các cột dọc để không sót vệt nào.
        columns = max(3, int((right - left) // 60) + 1)
        for index in range(columns):
            if columns > 1:
                x = left + (right - left) * index / (columns - 1)
            else:
                x = (left + right) / 2
            page.mouse.move(x, top)
            steps = max(1, int((bottom - top) // 10))
            for step in range(1, steps + 1):
                page.mouse.move(
                    x, top + (bottom - top) * step / steps
                )
                page.wait_for_timeout(15)
        page.wait_for_timeout(200)
        page.mouse.up()
        page.wait_for_timeout(600)
        return True
    except Exception:
        return False


_INVITE_CODE_DOM_JS = """() => {
    const isCode = (s) => /^[A-Z0-9]{6}$/.test((s || '').trim());
    // Đúng cấu trúc thật của panel (người dùng gửi HTML): mã
    // nằm trong một span có title chính là mã, chữ hiển thị
    // cũng là mã — lớp canvas chỉ phủ lên trên để che mắt.
    for (const el of document.querySelectorAll('[title]')) {
        const t = (el.getAttribute('title') || '').trim();
        if (isCode(t) && (el.textContent || '').trim() === t) {
            return t;
        }
    }
    // Dòng trạng thái cho trình đọc màn hình khi mã đã lộ:
    // "Đã tiết lộ mã lời mời: ATGXDX" / "Invite code revealed:".
    for (const el of document.querySelectorAll('span')) {
        if (el.childElementCount > 0) continue;
        const m = (el.textContent || '').match(
            /(?:mã lời mời|invite code)[^A-Z0-9]{0,12}([A-Z0-9]{6})/i
        );
        if (m) return m[1].toUpperCase();
    }
    for (const el of document.querySelectorAll(
        '[data-pel-impression*="invite_code"]'
    )) {
        const t = (el.textContent || '').trim();
        if (isCode(t)) return t;
        const title = (el.getAttribute('title') || '').trim();
        if (isCode(title)) return title;
    }
    // Cả thân trang: dòng thông báo tiết lộ mã có thể nằm ở
    // phần tử không phải span lá.
    const bodyText = document.body
        ? (document.body.textContent || '')
        : '';
    const ann = bodyText.match(
        /(?:mã lời mời|invite code)[^A-Z0-9]{0,20}([A-Z0-9]{6})/i
    );
    if (ann) return ann[1].toUpperCase();
    return '';
}"""


def _scan_once(page):
    """Đọc mã mời một lần: đọc thẳng từ DOM trước, quét panel sau.

    Mã nằm sẵn trong DOM của panel (span mang title là mã) —
    đọc được là khỏi cần copy hay tô gì cả. Bộ quét panel là
    dự phòng cho cấu trúc khác.
    """
    for script in (_INVITE_CODE_DOM_JS, _HARVEST_CODE_JS):
        try:
            found = page.evaluate(script) or ""
        except Exception:
            found = ""
        found = str(found).strip().upper()
        if re.fullmatch(r"[A-Z0-9]{6}", found):
            return found
    return ""


def _wait_panel_ready(page):
    """Chờ panel Invite mở xong; trả mã ngay nếu quét thấy sẵn.

    Panel sẵn sàng khi thấy lớp phủ che mã hoặc nút copy.
    Tối đa 10 giây (panel mở chậm qua proxy).
    """
    deadline = time.monotonic() + 10
    while time.monotonic() < deadline:
        if page.is_closed():
            return ""
        code = _scan_once(page)
        if code:
            return code
        try:
            if page.evaluate(_SCRATCH_RECT_JS):
                return ""
        except Exception:
            pass
        for name in (
            "Copy referral link",
            "Sao chép liên kết giới thiệu",
        ):
            button = page.get_by_role(
                "button", name=name, exact=False
            )
            try:
                if button.count() and button.first.is_visible():
                    return ""
            except Exception:
                pass
        page.wait_for_timeout(700)
    return ""


def _reveal_by_painting(page):
    """Tô mở lớp phủ cho tới khi lấy được mã (tối đa 4 lượt).

    Mỗi lượt tô xong đều kiểm chứng ngay: quét panel tìm mã
    (mã hiện ra sau lớp phủ là chữ đọc được), rồi bấm Copy
    referral link (nút đã xanh khi mã hiện) và bóc mã khỏi
    nội dung copy.
    """
    for attempt in range(4):
        try:
            box = page.evaluate(_SCRATCH_RECT_JS)
        except Exception:
            box = None
        if not box:
            return ""
        # Cuộn ô cào vào giữa tầm nhìn trước khi tô — ô nằm
        # lệch khỏi màn hình thì chuột tô vào hư không.
        try:
            page.evaluate(
                """(pt) => {
                    const el = document.elementFromPoint(
                        pt.x, pt.y
                    );
                    if (el) {
                        el.scrollIntoView({
                            block: 'center',
                            inline: 'center',
                        });
                    }
                }""",
                {
                    "x": box["x"] + box["width"] / 2,
                    "y": box["y"] + box["height"] / 2,
                },
            )
            page.wait_for_timeout(400)
            box = page.evaluate(_SCRATCH_RECT_JS) or box
        except Exception:
            pass
        if not _paint_reveal(page, box):
            return ""
        _status(
            "Đã tô lớp phủ che mã mời "
            f"(lần {attempt + 1}, ô {int(box['width'])}x"
            f"{int(box['height'])})."
        )
        code = _scan_once(page)
        if code:
            return code
        code = _harvest_via_copy_link(page)
        if code:
            return code
    return ""


def _scan_panel_code(page, seconds):
    """Quét chữ trong panel Mời tìm mã 6 ký tự, chờ tối đa vài giây."""
    deadline = time.monotonic() + seconds
    while time.monotonic() < deadline:
        if page.is_closed():
            return ""
        code = _scan_once(page)
        if code:
            return code
        page.wait_for_timeout(700)
    return ""


_INVITE_DEBUG_JS = """() => {
    const info = {url: location.href};
    const canvas = [...document.querySelectorAll('canvas')].find(
        (c) => /mã lời mời|invite code/i.test(
            c.getAttribute('aria-label') || ''
        )
    ) || [...document.querySelectorAll('canvas[role="button"]')][0];
    info.canvas_found = !!canvas;
    let node = canvas;
    for (let i = 0; i < 4 && node && node.parentElement; i++) {
        node = node.parentElement;
    }
    if (!node) {
        const anchor = [...document.querySelectorAll('button')].find(
            (b) => /copy referral link|sao chép liên kết/i.test(
                b.textContent || ''
            )
        ) || [...document.querySelectorAll('*')].find(
            (e) => e.childElementCount <= 3 &&
                /invite friends|mời bạn bè/i.test(e.textContent || '')
        );
        node = anchor;
        for (let i = 0; i < 6 && node && node.parentElement; i++) {
            node = node.parentElement;
        }
    }
    info.panel_html = node ? node.outerHTML.slice(0, 20000) : '';
    return JSON.stringify(info);
}
"""


def _dump_invite_debug(page):
    """Lưu cấu trúc panel Mời khi lấy mã thất bại để chẩn đoán.

    File invite_debug.html nằm cùng thư mục với accounts.xlsx.
    Cấu trúc panel của tài khoản MỚI (chưa tiết lộ mã) chỉ xem
    được ở máy người dùng — có nó mới sửa trúng được thay vì
    đoán mò theo ảnh chụp.
    """
    try:
        raw = page.evaluate(_INVITE_DEBUG_JS) or ""
        data_dir = (
            Path.home() / "AppData" / "Local" / "MuseAIHelper"
        )
        data_dir.mkdir(parents=True, exist_ok=True)
        target = data_dir / "invite_debug.html"
        target.write_text(str(raw), encoding="utf-8")
        _status(
            "Không lấy được mã mời — đã lưu cấu trúc panel vào "
            "invite_debug.html (cùng thư mục với accounts.xlsx); "
            "gửi file đó để chẩn đoán đúng chỗ."
        )
    except Exception:
        pass


def _harvest_invite_code(page):
    """Lấy mã mời của chính tài khoản này từ panel "Mời bạn bè".

    Bấm nút Mời/Invite ở góc phải trên → tô mở lớp phủ
    "Scratch to reveal" che mã (chưa tô thì nút copy còn mờ,
    copy không ra mã) → bấm "Copy referral link" và bóc mã
    khỏi nội dung copy. Dự phòng cuối: quét chữ trong panel.
    Không lấy được thì trả "" — tài khoản vẫn được lưu bình
    thường.
    """
    code = ""
    try:
        # Nút Mời có thể hiện muộn vài giây sau khi vào giao
        # diện (nhất là qua proxy chậm): chờ nó xuất hiện thay
        # vì thử đúng một lần rồi bỏ cuộc.
        button = None
        deadline = time.monotonic() + 20
        while button is None and time.monotonic() < deadline:
            if page.is_closed():
                return ""
            for name in ("Mời", "Invite"):
                candidate = page.get_by_role(
                    "button", name=name, exact=False
                )
                try:
                    if (
                        candidate.count()
                        and candidate.first.is_visible()
                    ):
                        button = candidate.first
                        break
                except Exception:
                    pass
            if button is None:
                page.wait_for_timeout(800)
        if button is None:
            return ""
        button.click(timeout=5000)
        # Chờ panel mở xong (hoặc nhận mã ngay nếu đã hiện sẵn),
        # thử copy — tài khoản đã mở mã thì nút copy hiệu lực sẵn.
        code = _wait_panel_ready(page)
        if not code:
            code = _harvest_via_copy_link(page)
        if not code:
            # Chưa tô mở lớp phủ thì nút copy còn mờ, copy
            # không ra mã: đưa chuột vào ô "Scratch to reveal",
            # nhấn giữ và tô phủ kín cho mã hiện ra, rồi copy
            # lại sau mỗi lượt tô.
            code = _reveal_by_painting(page)
        if not code:
            code = _scan_panel_code(page, 6)
    except Exception:
        code = ""
    finally:
        try:
            page.keyboard.press("Escape")
        except Exception:
            pass
    if not code:
        _dump_invite_debug(page)
    return code


def _locator_visible(locator):
    try:
        return locator.count() > 0 and locator.first.is_visible()
    except Exception:
        return False


def _locator_enabled(locator):
    try:
        return locator.count() > 0 and locator.first.is_enabled()
    except Exception:
        return False


# Gọi API native: các header đúng như hàm gọi API của trang tự
# làm (aT trong JS của muse.ai) — CSRF token, X-Hatch-Waterfall-Id
# (một UUID cho cả lượt thử, trang tự sinh khi bắt đầu lượt đăng
# ký) và X-Hatch-Caa-Reg-Entry-Point: login_home (điểm vào mặc
# định khi đăng ký từ trang chính). Header activation-source trang
# chỉ gửi khi có nguồn kích hoạt (luồng đăng ký thường không có)
# nên không gửi.
_API_FETCH_JS = """([url, payload, csrfToken, waterfallId]) => {
    const headers = {
        "Content-Type": "application/json",
        "Accept": "application/json",
        "X-Hatch-Caa-Reg-Entry-Point": "login_home"
    };
    if (csrfToken) {
        headers["X-Hatch-CSRF-Token"] = csrfToken;
    }
    if (waterfallId) {
        headers["X-Hatch-Waterfall-Id"] = waterfallId;
    }
    return fetch(url, {
        method: "POST",
        headers: headers,
        credentials: "same-origin",
        body: JSON.stringify(payload)
    }).then(async (response) => ({
        status: response.status,
        text: await response.text()
    }));
}"""


# Lấy CSRF token: POST /restart (không cần token) rồi đọc
# csrf_token trong JSON trả về — đúng cách trang đăng ký tự làm
# khi khởi tạo luồng auth (đã đọc trong JS của muse.ai).
_API_RESTART_JS = """([url, waterfallId]) => {
    const headers = {
        "Content-Type": "application/json",
        "Accept": "application/json"
    };
    if (waterfallId) {
        headers["X-Hatch-Waterfall-Id"] = waterfallId;
    }
    return fetch(url, {
    method: "POST",
    headers: headers,
    credentials: "same-origin",
    cache: "no-store",
    body: "{}"
}).then(async (response) => ({
    status: response.status,
    text: await response.text()
}))}"""


def _native_auth_url(page, path):
    """URL API cùng origin với trang đang mở.

    Gọi cứng https://muse.ai khi trang đã chuyển sang
    www.meta.ai thì fetch bị chặn: TypeError Failed to fetch,
    không có mã HTTP. Không đứng trên muse.ai/meta.ai thì
    trả None để phía gọi bỏ API và bấm form.
    """
    try:
        current = page.url or ""
    except Exception:
        current = ""
    parsed = urllib.parse.urlparse(current)
    host = (parsed.hostname or "").lower()
    on_site = host == "muse.ai" or host.endswith(".muse.ai") or (
        host == "meta.ai" or host.endswith(".meta.ai")
    )
    if parsed.scheme not in ("http", "https") or not parsed.netloc or not on_site:
        return None
    if not path.startswith("/"):
        path = "/" + path
    return f"{parsed.scheme}://{parsed.netloc}/api/auth/native{path}"


def _csrf_from_browser_request(page, waterfall_id, url):
    """POST /restart bằng phiên mạng của trình duyệt.

    fetch trong trang hay chết với Failed to fetch khi trang vừa
    chuyển miền. request của context không bị chặn CORS.
    """
    context = getattr(page, "context", None)
    request = getattr(context, "request", None)
    post = getattr(request, "post", None)
    if post is None:
        return None
    parsed = urllib.parse.urlparse(url)
    origin = f"{parsed.scheme}://{parsed.netloc}"
    headers = {
        "Content-Type": "application/json",
        "Accept": "application/json",
        "Origin": origin,
        "Referer": origin + "/",
    }
    if waterfall_id:
        headers["X-Hatch-Waterfall-Id"] = waterfall_id
    try:
        response = post(url, headers=headers, data="{}")
        text = response.text()
        status = response.status
    except Exception as error:
        _status(
            "Gọi /restart từ phiên trình duyệt không được "
            f"({_short_error(error)})."
        )
        return None
    return {"status": status, "text": text}


def _api_post(page, path, payload, csrf_token=None, waterfall_id=None):
    """Gọi một API native của muse.ai TỪ TRONG trình duyệt.

    fetch cùng origin nên request mang đúng cookie/phiên của
    trang — khác hẳn gọi từ ngoài bằng curl (bị 403 Forbidden
    ngay từ send-otp, đã thử 2026-11-12). csrf_token (lấy qua
    /restart) được gửi trong header X-Hatch-CSRF-Token — thiếu
    nó server trả 403 csrfFailed (gặp live 2026-11-12).
    waterfall_id (một UUID cho cả lượt thử) và điểm vào
    login_home được gửi như trang tự làm. Trả (status, data,
    raw_text); data là JSON đã parse hoặc None khi thân không
    phải JSON. Lỗi evaluate (trang đóng, fetch bị chặn) ném
    RuntimeError để phía gọi rơi về luồng DOM.
    """
    url = _native_auth_url(page, path)
    if not url:
        raise RuntimeError(
            f"Không gọi được API {path} từ trình duyệt "
            "(trang không ở muse.ai)."
        )
    try:
        result = page.evaluate(
            _API_FETCH_JS,
            [url, payload, csrf_token, waterfall_id],
        )
    except Exception as error:
        raise RuntimeError(
            f"Không gọi được API {path} từ trình duyệt "
            f"({_short_error(error)})"
        ) from error
    status = result.get("status", 0) if isinstance(result, dict) else 0
    text = result.get("text", "") if isinstance(result, dict) else ""
    data = None
    if text:
        try:
            data = json.loads(text)
        except (json.JSONDecodeError, ValueError):
            data = None
    return status, data, text


def _fetch_csrf_token(page, waterfall_id=None):
    """Lấy CSRF token cho luồng auth native qua POST /restart.

    Trả token (str) hoặc None khi lỗi (đã ghi log lý do). Token
    này trang đăng ký cũng tự lấy khi khởi tạo luồng auth — đọc
    từ JSON trả về của /restart, không đọc cookie. waterfall_id
    (nếu có) được gửi kèm như trang tự làm.
    """
    url = _native_auth_url(page, "/restart")
    if not url:
        try:
            where = page.url or "trống"
        except Exception:
            where = "trống"
        _status(
            "Trang không ở muse.ai "
            f"({where}) — bỏ API, bấm form email."
        )
        return None
    result = None
    last_error = None
    for attempt in (1, 2):
        try:
            result = page.evaluate(
                _API_RESTART_JS,
                [url, waterfall_id],
            )
            break
        except Exception as error:
            last_error = error
            # Trang vừa chuyển origin: fetch lần đầu hay chết
            # với Failed to fetch. Chờ một nhịp rồi gọi lại
            # đúng origin hiện tại.
            if attempt == 1:
                try:
                    page.wait_for_timeout(1500)
                except Exception:
                    pass
                url = _native_auth_url(page, "/restart") or url
                continue
    if result is None:
        _status(
            "Fetch trong trang không lấy được CSRF — "
            "gọi /restart từ phiên trình duyệt."
        )
        result = _csrf_from_browser_request(page, waterfall_id, url)
    if result is None:
        _status(
            "Không gọi được /restart để lấy CSRF token "
            f"({_short_error(last_error) if last_error else 'không có phản hồi'})."
        )
        return None
    status = result.get("status", 0) if isinstance(result, dict) else 0
    text = result.get("text", "") if isinstance(result, dict) else ""
    if not 200 <= status < 300:
        _status(
            f"Gọi /restart trả HTTP {status} ({_preview_body(text)})."
        )
        return None
    try:
        data = json.loads(text)
    except (json.JSONDecodeError, ValueError):
        _status("Gọi /restart trả về không phải JSON.")
        return None
    token = data.get("csrf_token") if isinstance(data, dict) else None
    if not isinstance(token, str) or not token:
        _status("Gọi /restart không trả về csrf_token.")
        return None
    return token


# register-completion trả 403 registrationBlocked: Meta không cho
# tạo tài khoản trên IP này — cùng bản chất với hộp thoại
# "Something went wrong" ở luồng bấm nút, nên được báo PROXY_BURN
# như nhau (gặp live 2026-11-12: 4/5 luồng cùng lúc).
REGISTRATION_BLOCKED = "registration_blocked"


def _api_post_authed(page, path, payload, token_box):
    """Gọi API native kèm CSRF token trong token_box (dict có khóa
    "token" và "waterfall_id"). Gặp lỗi csrfFailed thì lấy token
    mới qua /restart rồi thử lại đúng một lần (server tự gợi ý
    "Refresh the page and try again")."""
    status, data, text = _api_post(
        page, path, payload, token_box.get("token"),
        token_box.get("waterfall_id"),
    )
    if status == 403 and "csrfFailed" in (text or ""):
        _status("CSRF token hết hiệu lực — lấy token mới rồi thử lại...")
        fresh = _fetch_csrf_token(page, token_box.get("waterfall_id"))
        if fresh:
            token_box["token"] = fresh
            status, data, text = _api_post(
                page, path, payload, fresh, token_box.get("waterfall_id")
            )
    return status, data, text


# Đồng bộ phiên web sau khi hoàn tất hồ sơ qua API — đúng cách
# trang đăng ký tự làm (đã đọc trong JS của muse.ai): POST form ẩn
# tới /hatch/session/bootstrap/ kèm frl_access_token, kèm đường
# dẫn đích trong sessionStorage. Server đặt cookie phiên rồi
# chuyển tới trang tiếp theo (checkpoint nhập thẻ hoặc app). Không
# có bước này thì trình duyệt chưa có phiên — mở lại trang chỉ thấy
# khung đăng nhập (gặp live 2026-11-12).
_API_BOOTSTRAP_JS = """([frlToken, returnTo]) => {
    if (sessionStorage.getItem("auth_meta_session_bootstrap_attempted") === "1") {
        return "already_attempted";
    }
    sessionStorage.setItem("auth_meta_session_bootstrap_attempted", "1");
    if (returnTo && returnTo !== "/") {
        sessionStorage.setItem("auth_meta_post_login_return_to", returnTo);
    } else {
        sessionStorage.removeItem("auth_meta_post_login_return_to");
    }
    const form = document.createElement("form");
    form.method = "POST";
    form.action = new URL("/hatch/session/bootstrap/", window.location.origin).toString();
    form.enctype = "application/x-www-form-urlencoded";
    form.hidden = true;
    const input = document.createElement("input");
    input.type = "hidden";
    input.name = "frl_access_token";
    input.value = frlToken;
    form.appendChild(input);
    document.body.appendChild(form);
    form.submit();
    return "submitted";
}"""


def _resolve_redirect_path(redirect_to):
    """Chuẩn hoá redirect_to thành đường dẫn nội bộ, như code web
    tự làm: phải là chuỗi bắt đầu bằng "/" (không phải "//"), dài
    ≤ 4096, không chứa "\\"; còn không thì "/"."""
    if not isinstance(redirect_to, str):
        return "/"
    value = redirect_to.strip()
    if (
        not value
        or len(value) > 4096
        or "\\" in value
        or not value.startswith("/")
        or value.startswith("//")
    ):
        return "/"
    return value


def _bootstrap_session(page, frl_token, redirect_to):
    """Đồng bộ phiên web bằng form bootstrap (xem _API_BOOTSTRAP_JS).
    Trả True khi đã gửi form (trang sẽ tự chuyển tới bước tiếp
    theo), False khi lỗi hoặc đã đồng bộ rồi trong tab này (phía
    gọi mở thẳng trang đích thay thế). Token phiên không bao giờ
    được ghi ra log."""
    path = _resolve_redirect_path(redirect_to)
    try:
        result = page.evaluate(_API_BOOTSTRAP_JS, [frl_token, path])
    except Exception as error:
        _status(
            "Không gửi được form đồng bộ phiên "
            f"({_short_error(error)})."
        )
        return False
    if result != "submitted":
        return False
    _status("Đã gửi form đồng bộ phiên — đang chờ trang tiếp theo...")
    page.wait_for_timeout(1500)
    try:
        page.wait_for_load_state("domcontentloaded", timeout=30000)
    except Exception:
        pass
    return True


def _preview_body(text, limit=200):
    """Một dòng xem trước ngắn của thân phản hồi lỗi (để ghi log).

    Chỉ dùng cho phản hồi LỖI (thân thường là mã/thông báo lỗi).
    Phản hồi thành công không bao giờ ghi thân ra log vì có thể
    chứa token — chỉ ghi tên trường.
    """
    return (text or "").replace("\n", " ").replace("\r", " ")[:limit]


def _api_response_has_challenge(data, text):
    """API có yêu cầu kiểm tra thêm (captcha/thử thách) không?

    Chỉ soi tên trường và đoạn text ngắn — không đọc giá trị nhạy
    cảm. Gặp thử thách thì luồng API dừng lại để luồng DOM mở
    trình duyệt cho người dùng xử lý bằng tay, không bỏ qua.
    """
    haystack = ""
    if isinstance(data, dict):
        haystack += " ".join(str(key) for key in data.keys()).lower()
        for key in ("error", "message", "code"):
            value = data.get(key)
            if isinstance(value, str):
                haystack += " " + value.lower()
    haystack += " " + (text or "")[:500].lower()
    return any(
        word in haystack
        for word in (
            "captcha",
            "challenge",
            "verify you are human",
            "human verification",
        )
    )


def _wait_for_code_from_mail(page, mailbox, existing_ids,
                             watch_block=False, new_account_only=False):
    """Chờ mã OTP trong hộp thư, không cần form mã trên trang
    (dùng cho luồng API — trang vẫn đang ở bước email). Nhịp và
    thời gian chờ giống hệt _wait_for_verification_code.
    watch_block: đăng ký Meta — trang báo từ chối thì bỏ proxy
    ngay, không chờ hết giờ hộp thư.
    """
    timeout_seconds = (
        GMAIL_CODE_TIMEOUT_SECONDS if new_account_only else CODE_TIMEOUT_SECONDS
    )
    deadline = time.monotonic() + timeout_seconds
    warned = False
    while time.monotonic() < deadline:
        if page.is_closed():
            raise RuntimeError("Cửa sổ Chromium đã đóng trước khi xác minh.")
        _raise_if_muse_waitlist(page)
        if watch_block:
            _meta_raise_if_blocked(page)
        try:
            code = _verification_code_from_new_messages(
                mailbox, existing_ids, new_account_only=new_account_only
            )
        except _ExistingAccountError:
            raise
        except Exception:
            if not warned:
                _status("Kiểm tra hộp thư bị rớt kết nối — đang thử lại...")
                warned = True
            code = None
        if code:
            return code
        page.wait_for_timeout(4000)
    if new_account_only:
        detail = (
            "OTP_TIMEOUT: Chờ quá 2 phút (120 giây) không thấy mã xác minh "
            "về mail tổng — bỏ tài khoản này."
        )
        _status(detail)
        raise TimeoutError(detail)
    raise TimeoutError(
        f"Không tìm thấy mã xác minh mới trong hộp thư "
        f"{mailbox['provider']} sau {timeout_seconds} giây."
    )


def _try_send_otp_api(page, email, token_box):
    """Gửi OTP qua API native. Trả True khi đã gửi, False khi lỗi
    (ghi log lý do) để phía gọi bấm nút Continue trên form đã điền
    sẵn. Form email phải được điền trước khi gọi hàm này."""
    try:
        status, data, text = _api_post_authed(
            page, "/send-otp", {"contact_point": email, "region": "US"},
            token_box,
        )
    except Exception as error:
        _status(
            "Gọi API gửi OTP không được "
            f"({_short_error(error)}) — dùng nút bấm."
        )
        return False
    if _api_response_has_challenge(data, text):
        _status(
            "API gửi OTP yêu cầu kiểm tra thêm — dùng nút bấm để "
            "bạn xử lý trên trình duyệt."
        )
        return False
    if not 200 <= status < 300:
        _status(
            f"API gửi OTP trả HTTP {status} "
            f"({_preview_body(text)}) — dùng nút bấm thay thế."
        )
        return False
    if isinstance(data, dict):
        keys = ", ".join(sorted(data.keys())) or "trống"
        _status(f"API gửi OTP OK (trả về: {keys}).")
    return True


def _try_confirm_otp_api_full(page, code, token_box):
    """Xác nhận OTP qua API, trả về toàn bộ dict JSON (None khi
    lỗi). Phía gọi đọc registration_state trong đó để biết tài
    khoản cần hoàn tất hồ sơ hay đã đăng ký xong (chế độ đăng
    nhập Muse bằng tài khoản Meta)."""
    digits = re.sub(r"\D", "", code or "")
    if len(digits) != 6:
        _status("Mã OTP không đủ 6 số — dùng nút bấm.")
        return None
    try:
        # Trang thật gửi thêm security_key_related_origins ở
        # confirm-otp. Thiếu trường này server báo
        # "Enter the security code" dù otp_code đã có.
        status, data, text = _api_post_authed(
            page, "/confirm-otp",
            {
                "otp_code": digits,
                "remember_device": True,
                "security_key_related_origins": False,
            },
            token_box,
        )
    except Exception as error:
        _status(
            "Gọi API xác nhận OTP không được "
            f"({_short_error(error)}) — dùng nút bấm."
        )
        return None
    if _api_response_has_challenge(data, text):
        _status(
            "API xác nhận OTP yêu cầu kiểm tra thêm — dùng nút bấm "
            "để bạn xử lý trên trình duyệt."
        )
        return None
    if not 200 <= status < 300:
        _status(
            f"API xác nhận OTP trả HTTP {status} "
            f"({_preview_body(text)}) — dùng nút bấm thay thế."
        )
        return None
    if not isinstance(data, dict):
        _status("API xác nhận OTP trả về không phải JSON — dùng nút bấm.")
        return None
    state = data.get("registration_state")
    requires_name = bool(data.get("requires_name"))
    _status(
        "API xác nhận OTP OK (trạng thái: "
        f"{state}; cần tên: {'có' if requires_name else 'không'})."
    )
    return data


def _try_confirm_otp_api(page, code, token_box):
    """Xác nhận OTP qua API. Trả (tos_content_version, requires_name)
    khi ra bước hoàn tất hồ sơ, None khi lỗi (ghi log lý do) để phía
    gọi rơi về điền mã vào form (form tự gửi khi đủ số).
    requires_name: server có bắt nhập họ tên ở bước hoàn tất hồ sơ
    không — trang tự đọc cờ này từ kết quả xác nhận OTP và chỉ gửi
    first_name/last_name khi cờ bật (thiếu tên khi bị bắt thì
    register-completion trả 400 invalidRequest)."""
    data = _try_confirm_otp_api_full(page, code, token_box)
    if data is None:
        return None
    state = data.get("registration_state")
    tos = data.get("tos") or {}
    tos_version = tos.get("content_version") if isinstance(tos, dict) else None
    requires_name = bool(data.get("requires_name"))
    if state != "completion_required" or not tos_version:
        _status(
            "Xác nhận OTP xong nhưng không ra bước hoàn tất hồ "
            "sơ — dùng nút bấm."
        )
        return None
    return tos_version, requires_name


def _try_register_completion_api(page, tos_version, token_box,
                                 birth_date=None, include_names=False):
    """Hoàn tất hồ sơ qua API. Trả dict JSON trả về khi xong (phía
    gọi đọc redirect_to / checkpoint_url / auth_meta_session trong
    đó để đồng bộ phiên web), REGISTRATION_BLOCKED khi Meta chặn
    tạo tài khoản trên IP này, None khi lỗi khác (ghi log lý do).
    birth_date: ngày sinh dùng cho API; không có thì tự sinh ngẫu
    nhiên (trên 18 tuổi). include_names: kèm first_name/last_name
    ("Long"/"long", như form điền tay) — chỉ bật khi kết quả xác
    nhận OTP báo requires_name, đúng như trang tự làm; thiếu tên
    khi bị bắt thì server trả 400 invalidRequest (gặp live
    2026-11-12). Luồng API KHÔNG điền form hồ sơ trước — tải lại
    trang để lấy form làm mất trạng thái luồng (chưa có phiên) và
    trang về khung đăng nhập (gặp live 2026-11-12)."""
    if birth_date is None:
        birth_date = _random_birth_date()
    _status(
        "Đang hoàn tất hồ sơ qua API (ngày sinh "
        f"{birth_date.day:02d}/{birth_date.month:02d}/{birth_date.year}"
        f"{'; kèm tên' if include_names else ''})..."
    )
    payload = {
        "date_of_birth": birth_date.isoformat(),
        "tos_content_version": tos_version,
        "remember_device": True,
    }
    if include_names:
        payload["first_name"] = "Long"
        payload["last_name"] = "long"
    try:
        status, data, text = _api_post_authed(
            page,
            "/register-completion",
            payload,
            token_box,
        )
    except Exception as error:
        _status(
            "Gọi API hoàn tất hồ sơ không được "
            f"({_short_error(error)})."
        )
        return None
    if _api_response_has_challenge(data, text):
        _status(
            "API hoàn tất hồ sơ yêu cầu kiểm tra thêm — mở lại trang "
            "để bạn xử lý trên trình duyệt."
        )
        return None
    if not 200 <= status < 300:
        if (
            status == 403
            and isinstance(data, dict)
            and data.get("type") == "registrationBlocked"
        ):
            _status(
                "API hoàn tất hồ sơ bị chặn tạo tài khoản "
                "(registrationBlocked) — IP này bị Meta chặn."
            )
            return REGISTRATION_BLOCKED
        _status(
            f"API hoàn tất hồ sơ trả HTTP {status} "
            f"({_preview_body(text)})."
        )
        return None
    if isinstance(data, dict) and data:
        keys = ", ".join(sorted(data.keys()))
        nxt = data.get("redirect_to") or "(không có)"
        _status(f"API hoàn tất hồ sơ OK (trả về: {keys}; chuyển tới: {nxt}).")
    _status("Đã hoàn tất hồ sơ qua API.")
    return data if isinstance(data, dict) else {}


def _bootstrap_from_completion(page, completion, done_label):
    """Đồng bộ phiên web từ kết quả API (register-completion hoặc
    confirm-otp ở chế độ đăng nhập): gửi form bootstrap như trang
    tự làm để trình duyệt nhận cookie phiên; không có token phiên
    thì mở thẳng redirect_to server trả về."""
    frl_token = None
    session = completion.get("auth_meta_session")
    if isinstance(session, dict):
        frl_token = session.get("frl_access_token")
    redirect_to = completion.get("redirect_to")
    if isinstance(frl_token, str) and frl_token:
        _status(f"{done_label} — đang đồng bộ phiên web...")
        bootstrapped = _bootstrap_session(page, frl_token, redirect_to)
    else:
        _status(
            f"{done_label} nhưng không có token phiên — mở thẳng "
            "trang đích thay thế."
        )
        bootstrapped = False
    if not bootstrapped:
        path = _resolve_redirect_path(redirect_to)
        _status(f"{done_label} — tới bước tiếp theo ({path})...")
        page.goto(
            SIGNUP_URL.rstrip("/") + path,
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )


_ACCOUNT_CHOOSER_MARKERS = (
    "continue as",
    "switch account",
    "switch accounts",
    "not you",
    "chọn tài khoản",
    "tiếp tục với tư cách",
    "đổi tài khoản",
    # Màn "Continue with your Meta Account" (dự phòng — đã có
    # _handle_meta_account_link xử lý chính xác trước, chỗ này
    # chỉ để màn đó không lọt qua như màn hình lạ):
    "continue with your meta account",
    "we found a meta account",
    "will have access to muse",
)


_META_LINK_SCREEN_MARKERS = (
    "continue with your meta account",
    "we found a meta account",
    "will have access to muse",
)


def _meta_account_link_screen(page, body_text=None):
    """Màn "Continue with your Meta Account" có hiện không —
    Meta đã liên kết sẵn một tài khoản theo email/thông tin đã
    nhập (ghi ở phía server nên xoá cookie cũng không xoá được)
    và hỏi có dùng tài khoản đó không. Trả về email hiện trên
    thẻ tài khoản, "" khi màn hiện mà không đọc được email,
    None khi không phải màn này. Không bao giờ ném lỗi."""
    try:
        if body_text is None:
            body_text = page.locator("body").inner_text(timeout=2000)
    except Exception:
        body_text = ""
    if not any(m in (body_text or "").lower() for m in _META_LINK_SCREEN_MARKERS):
        return None
    try:
        heading = page.get_by_text(
            "Continue with your Meta Account", exact=True
        )
        if not (heading.count() and heading.first.is_visible()):
            return None
    except Exception:
        return None
    try:
        candidates = page.get_by_text(_ACCOUNT_EMAIL_RE)
        best = None
        best_len = None
        for index in range(candidates.count()):
            try:
                text = candidates.nth(index).inner_text(timeout=1000)
            except Exception:
                continue
            found = _ACCOUNT_EMAIL_RE.findall(text or "")
            if not found:
                continue
            # Phần tử nhỏ nhất chứa email thường là chính ô email
            # trên thẻ (phần tử cha lớn chứa cả trang).
            if best is None or len(text) < best_len:
                best = found[0]
                best_len = len(text)
        if best:
            return best
    except Exception:
        pass
    return ""


def _wait_for_link_screen_gone(page, timeout_seconds=15):
    """Chờ màn "Continue with your Meta Account" rời khỏi trang
    sau khi đã bấm Continue — chờ tới khi màn đó biến mất hoặc
    URL đổi, tối đa timeout_seconds. Trả True khi màn đã rời,
    False khi hết giờ mà màn vẫn còn. Không bao giờ ném lỗi.

    BẮT BUỘC phải chờ ở đây: vòng lặp của hàm gọi sẽ đọc lại
    body ngay sau khi hàm này trả về — nếu màn liên kết vẫn
    còn (trang chưa chuyển xong) mà hàm gọi lại gọi
    _handle_meta_account_link thì bấm Continue lần 2 vào cùng
    một màn (gặp live 2026-11-14 08:59: bấm 2 lần cách nhau
    1 giây rồi rơi vào màn chọn tài khoản không có email cần
    đăng nhập → FAIL)."""
    try:
        url_before = page.url
    except Exception:
        url_before = None
    deadline = time.monotonic() + timeout_seconds
    while time.monotonic() < deadline:
        if page.is_closed():
            return True
        try:
            if url_before is not None and page.url != url_before:
                return True
        except Exception:
            pass
        if _meta_account_link_screen(page) is None:
            return True
        page.wait_for_timeout(500)
    return False


def _handle_meta_account_link(page, email, allow_create_new, body_text=None):
    """Xử lý màn "Continue with your Meta Account".

    Trả về:
    - "continue": email trên thẻ khớp email cần đăng nhập, đã
      bấm "Continue".
    - "create-new": email không khớp, đang tạo tài khoản mới nên
      bấm "Create new account".
    - "stop": email không khớp (hoặc không đọc được) mà đang
      đăng nhập một tài khoản cụ thể — dừng lại, TUYỆT ĐỐI
      không bấm "Continue" (đó là đăng nhập tài khoản cũ).
    - "absent": không phải màn này.
    Log ghi rõ email hiện ra có khớp hay không (chỉ ghi email,
    không ghi mật khẩu). Không bao giờ ném lỗi."""
    try:
        shown = _meta_account_link_screen(page, body_text=body_text)
    except Exception:
        return "absent"
    if shown is None:
        return "absent"
    if not shown:
        _status(
            "Màn 'Continue with your Meta Account' hiện ra nhưng "
            "không đọc được email trên thẻ — dừng lại, không bấm "
            "Continue."
        )
        return "stop"
    if shown.strip().lower() == (email or "").strip().lower():
        _status(
            "Màn liên kết tài khoản Meta: email hiện ra "
            f"({shown}) khớp tài khoản Meta đã đăng ký — bấm Continue."
        )
        if _click_linked_meta_continue(page):
            _status(
                "Đã bấm Continue trên thẻ Meta — không bấm "
                "Create new account."
            )
            # Bấm xong phải chờ màn này RỜI KHỎI trang rồi mới trả
            # về (xem _wait_for_link_screen_gone): nếu không, vòng
            # lặp của hàm gọi đọc lại body ngay và bấm Continue
            # lần 2 vào cùng một màn khi trang chưa chuyển xong
            # (live 2026-11-14: bấm đúp cách nhau 1 giây).
            if not _wait_for_link_screen_gone(page):
                _status(
                    "Đã bấm Continue ở màn liên kết tài khoản Meta nhưng màn đó vẫn còn sau "
                    "15 giây — trang chuyển chậm hoặc lần bấm chưa ăn; lần kiểm tra sau có thể "
                    "bấm lại (cách lần này hơn 15 giây, không còn là bấm đúp)."
                )
            return "continue"
        return "stop"
    _status(
        "Màn liên kết tài khoản Meta: email hiện ra "
        f"({shown}) KHÔNG khớp email cần đăng nhập — không bấm "
        "Continue, cũng không bấm Create new account."
    )
    if allow_create_new:
        try:
            link = page.get_by_text("Create new account", exact=True)
            target = _first_visible(link)
            if target is not None:
                target.click(timeout=5000)
                _status(
                    "Đã bấm 'Create new account' để tạo tài khoản "
                    "mới thay vì dùng tài khoản cũ."
                )
                return "create-new"
        except Exception:
            pass
    return "stop"


def _email_login_form_visible(page):
    """Đúng màn "Log in or create an account".

    Chỉ nhận khi tiêu đề đó đang hiện. Ô email còn trong trang
    không tính — thẻ Meta và bước sau vẫn có thể còn ô đó.
    Bấm Continue thêm một lần trên đúng màn này làm Muse quay
    về form đăng nhập.
    """
    try:
        heading = page.get_by_text(
            "Log in or create an account", exact=True
        )
        return bool(heading.count() and heading.first.is_visible())
    except Exception:
        return False


_CARD_CONTINUE_JS = r"""
() => {
  const norm = (value) => (value || "").replace(/\s+/g, " ").trim().toLowerCase();
  document.querySelectorAll("[data-muse-card-continue]").forEach((el) => {
    el.removeAttribute("data-muse-card-continue");
  });
  const all = [...document.querySelectorAll("body *")];
  const marker = all.find((el) => {
    const direct = [...el.childNodes]
      .filter((node) => node.nodeType === 3)
      .map((node) => node.textContent || "")
      .join("");
    if (/will have access to muse/i.test(direct) && direct.trim().length < 80) {
      return true;
    }
    const inner = el.innerText || "";
    return /will have access to muse/i.test(inner) && inner.length < 80;
  });
  if (!marker) return "";
  const createNew = all.find((el) => {
    const direct = norm(
      [...el.childNodes]
        .filter((node) => node.nodeType === 3)
        .map((node) => node.textContent || "")
        .join("")
    );
    return direct === "create new account";
  });
  const usable = (el) => {
    if (createNew && (el === createNew || el.contains(createNew))) return false;
    const label = norm(el.innerText || el.getAttribute("aria-label") || "");
    if (label.includes("create new") || label.includes("new account")) return false;
    if (label && label !== "continue") return false;
    if (/will have access to muse/i.test(el.innerText || "") && (el.innerText || "").length > 40) {
      return false;
    }
    const box = el.getBoundingClientRect();
    if (box.width < 100 || box.height < 28 || box.height > 80) return false;
    if (box.bottom <= 0 || box.top >= window.innerHeight) return false;
    if (createNew) {
      const linkBox = createNew.getBoundingClientRect();
      if (linkBox.height > 0 && box.top >= linkBox.top - 2) return false;
    }
    const style = getComputedStyle(el);
    if (style.display === "none" || style.visibility === "hidden") return false;
    if (el.disabled || el.getAttribute("aria-disabled") === "true") return false;
    return true;
  };
  let node = marker.parentElement;
  for (let depth = 0; depth < 12 && node && node !== document.body; depth += 1) {
    const blob = norm(node.innerText);
    if (blob.includes("log in or create an account")) break;
    const buttons = [...node.querySelectorAll('button, [role="button"], a')].filter(usable);
    let picked = buttons.sort(
      (left, right) => right.getBoundingClientRect().width - left.getBoundingClientRect().width
    )[0];
    if (!picked && depth <= 6) {
      const blocks = [...node.querySelectorAll("div")].filter((el) => {
        if (!usable(el)) return false;
        const bg = getComputedStyle(el).backgroundColor || "";
        const match = bg.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?\)/);
        if (!match) return false;
        const red = Number(match[1]);
        const green = Number(match[2]);
        const blue = Number(match[3]);
        const alpha = match[4] === undefined ? 1 : Number(match[4]);
        if (alpha < 0.4) return false;
        if (red > 245 && green > 245 && blue > 245) return false;
        return blue > red + 20 && blue > 70;
      });
      picked = blocks.sort(
        (left, right) => right.getBoundingClientRect().width - left.getBoundingClientRect().width
      )[0];
    }
    if (picked) {
      picked.setAttribute("data-muse-card-continue", "1");
      return "ok";
    }
    node = node.parentElement;
  }
  return "";
}
"""


def _email_field_visible(page):
    """Ô "Mobile number or email" của form đăng nhập còn hiện không.

    Nút Continue của ô này còn trong trang thì bấm nhầm sẽ kéo
    Muse về đúng màn đăng nhập. Bấm tay trên thẻ Meta thì không
    đụng nút đó.
    """
    try:
        field = page.get_by_role(
            "textbox", name="Mobile number or email"
        )
        return bool(field.count() and field.first.is_visible())
    except Exception:
        return False


def _click_linked_meta_continue(page, timeout_seconds=8):
    """Bấm một lần nút xanh trên thẻ "Continue with your Meta Account".

    Một lần là đủ: trang sang xác minh, hoặc thẳng tới bước thẻ.
    Nút xanh đôi khi chưa có chữ — vẫn là nút nằm trên dòng
    "Create new account", cùng khối với "will have access to Muse".
    Không bấm "Create new account". Không bấm Continue của form
    "Mobile number or email" và không bấm nút trống đầu trang
    (nút Back): hai nút đó kéo về màn đăng nhập, bấm tay trên
    nút xanh thì không bị.
    """
    deadline = time.monotonic() + timeout_seconds
    while time.monotonic() < deadline:
        if page.is_closed():
            return False
        try:
            marked = page.evaluate(_CARD_CONTINUE_JS)
        except Exception:
            marked = ""
        if marked == "ok":
            try:
                target = page.locator("[data-muse-card-continue='1']")
                if target.count() and target.first.is_visible():
                    target.first.click(timeout=5000)
                    return True
            except Exception:
                pass
            page.wait_for_timeout(300)
            continue
        # Chưa đánh dấu được nút trên thẻ. Form đăng nhập còn
        # trên trang thì không bấm Continue của form đó — bấm
        # nhầm là quay về màn "Mobile number or email".
        if _email_login_form_visible(page) or _email_field_visible(page):
            page.wait_for_timeout(300)
            continue
        try:
            named = page.get_by_role(
                "button", name="Continue", exact=True
            )
            if named.count() == 1:
                button = named.first
                if button.is_visible() and button.is_enabled():
                    label = (button.inner_text(timeout=500) or "").strip().lower()
                    if "create new" not in label and "new account" not in label:
                        button.click(timeout=5000)
                        return True
        except Exception:
            pass
        page.wait_for_timeout(300)
    return False


def _account_chooser_visible(body_text):
    """Trang có đang hiện màn chọn tài khoản không (Meta đưa ra
    khi có nhiều tài khoản để chọn — bấm nhầm là đăng nhập vào
    tài khoản cũ)."""
    return any(
        marker in body_text for marker in _ACCOUNT_CHOOSER_MARKERS
    )


def _click_account_chooser_entry(page, email):
    """Bấm vào mục tài khoản khớp email cần đăng nhập trên màn
    chọn tài khoản. Trả True khi bấm được, False khi không thấy
    mục đó (không bấm nhầm tài khoản khác)."""
    try:
        entry = page.get_by_text(email, exact=False)
        if entry.count() and entry.first.is_visible():
            entry.first.click(timeout=5000)
            _status(
                "Màn chọn tài khoản: đã chọn đúng email cần "
                "đăng nhập."
            )
            return True
    except Exception:
        pass
    return False


def _wait_for_profile_or_card(page, email=None, timeout_ms=15000,
                              allow_create_new=False):
    """Chờ một trong hai màn hình sau khi mã OTP đã xác nhận ở
    chế độ đăng nhập: form hồ sơ ("profile" — tài khoản Meta
    chưa hoàn tất hồ sơ Muse, cần điền) hoặc bước nhập thẻ
    ("card" — tài khoản đã đăng ký xong, đi thẳng tới thẻ).
    Trả về None khi hết giờ mà không thấy màn hình nào, và
    "chooser" khi Meta hiện màn chọn / liên kết tài khoản mà
    không có email cần đăng nhập trong đó (dừng lại thay vì bấm
    nhầm tài khoản cũ). Màn "Continue with your Meta Account"
    được xử lý TRƯỚC màn chọn chung: khớp email mới bấm
    Continue, không khớp thì tạo tài khoản mới (đăng ký) hoặc
    dừng (đăng nhập). Trả về "logged-in" khi tài khoản ĐÃ vào
    thẳng giao diện chat Muse — xảy ra sau khi bấm Continue ở
    màn liên kết mà email khớp: tài khoản đã đăng nhập sẵn,
    không còn form hồ sơ hay form thẻ nào để điền nữa.
    """
    card_markers = (
        "card number",
        "card details",
        "enter your card",
        "add a card",
        "payment method",
    )
    deadline = time.monotonic() + timeout_ms / 1000
    link_clicked = False
    while time.monotonic() < deadline:
        if page.is_closed():
            return None
        _reject_facebook_proxy(page)
        _raise_if_muse_waitlist(page)
        try:
            body = page.locator("body").inner_text(timeout=2000).lower()
        except Exception:
            body = ""
        # Đã bấm Continue trên thẻ Meta một lần rồi mà màn vẫn
        # còn: chờ trang chuyển, không bấm lần 2. Lần 2 làm
        # Muse quay về form "Mobile number or email".
        if link_clicked and _meta_account_link_screen(
            page, body_text=body
        ) is not None:
            page.wait_for_timeout(1000)
            continue
        # Màn "Continue with your Meta Account": Meta đã đăng ký
        # trước nên màn này là đường đăng nhập. Khớp email thì
        # bấm Continue, rồi mới tới xác minh / ảnh / thẻ.
        link = _handle_meta_account_link(
            page, email, allow_create_new, body_text=body
        )
        if link == "continue":
            link_clicked = True
        if link in ("continue", "create-new"):
            page.wait_for_timeout(1000)
            continue
        if link == "stop":
            return "chooser"
        if _email_login_form_visible(page):
            _status(
                "Đang ở form nhập email — không bấm Continue nữa."
            )
            return "email-form"
        # Sau Continue: "Confirm you're human" hoặc trang ảnh
        # phải xử lý trước bước thẻ.
        try:
            if _meta_checkpoint_visible(page) or _meta_selfie_page_visible(page):
                return "checkpoint"
        except Exception:
            pass
        if _profile_form_present(page):
            return "profile"
        if _age_method_chooser_visible(page, body):
            if _open_card_form_from_age_chooser(page):
                return "card"
            page.wait_for_timeout(500)
            continue
        if any(marker in body for marker in card_markers):
            return "card"
        # Đã vào thẳng giao diện chat thì không còn form thẻ.
        # Chỉ kết luận vậy khi không còn màn liên kết, xác minh
        # hay form thẻ.
        if _is_muse_chat_ui(page):
            return "logged-in"
        if _account_chooser_visible(body):
            # Màn chọn tài khoản: chỉ bấm khi thấy đúng email
            # cần đăng nhập; không thấy thì dừng ngay, không bấm
            # nhầm sang tài khoản cũ đang hiện trên màn hình.
            if email and email.lower() in body:
                if _click_account_chooser_entry(page, email):
                    page.wait_for_timeout(1000)
                    continue
            return "chooser"
        page.wait_for_timeout(500)
    return None


def _handle_login_checkpoint(page, timeout_seconds=240):
    """Xử lý các màn xác minh của Meta khi đăng nhập Muse bằng
    tài khoản Meta.

    Sau OTP, Meta có thể đưa trình duyệt sang
    auth.meta.com/checkpoints/... bắt xác minh người thật (gặp live
    2026-11-13 15:40) — màn này có hai dạng như ở luồng đăng ký
    Meta: (A) chỉ có nút Continue — bấm thì hiện CAPTCHA; (B)
    CAPTCHA đã hiện — giải xong mới bấm được Continue. Qua CAPTCHA
    rồi Meta có thể bắt up ảnh selfie tiếp (hên xui từng tài
    khoản, gặp live 2026-11-13 15:51) — up file selfie đã lưu ở
    tab Meta rồi bấm Continue. Qua hết thì về bước nhập thẻ (hoặc
    form hồ sơ). CAPTCHA giải qua CapSolver (key đã lưu ở tab
    Meta); chưa có key / chưa có file selfie thì chờ người dùng
    làm tay trong trình duyệt. Trả True khi đã qua hết các màn
    xác minh (hoặc ngay từ đầu không có màn nào), False khi hết
    giờ / hết cách mà vẫn còn. Lỗi giải CAPTCHA thì ném
    RuntimeError như luồng Meta.
    """
    checkpoint = _meta_checkpoint_visible(page)
    selfie = _meta_selfie_page_visible(page)
    if not checkpoint and not selfie:
        return True
    if checkpoint:
        _status(
            "Meta bắt xác minh người thật sau OTP "
            "('Confirm you're human') — đang xử lý..."
        )
    else:
        _status("Meta bắt up ảnh selfie sau OTP — đang xử lý...")
    api_key = _capsolver_key()
    if checkpoint and not api_key:
        _status(
            "Chưa lưu CapSolver API key — giải CAPTCHA tay trong "
            "cửa sổ Chromium; tool chờ tối đa "
            f"{timeout_seconds // 60} phút."
        )
    selfie_path = _load_selfie_path()
    selfie_uploaded = False
    selfie_manual_warned = False
    deadline = time.monotonic() + timeout_seconds
    captcha_solved = set()
    checkpoint_clicks = 0
    captcha_stuck = 0
    while time.monotonic() < deadline:
        if page.is_closed():
            return False
        _reject_facebook_proxy(page)
        checkpoint = _meta_checkpoint_visible(page)
        selfie = _meta_selfie_page_visible(page)
        if not checkpoint and not selfie:
            _status("Đã qua các bước xác minh của Meta.")
            return True
        if not checkpoint:
            # Checkpoint đã qua (hoặc không có), chỉ còn trang
            # selfie — up ảnh rồi bấm nút xác nhận.
            if not selfie_uploaded and selfie_path is not None:
                ok, reason = _meta_upload_selfie(page, selfie_path)
                if ok:
                    selfie_uploaded = True
                    _status("Đã up ảnh selfie cho bước xác minh.")
                else:
                    _status(
                        "Up ảnh selfie chưa được "
                        f"({reason}) — thử lại ở lần sau, hoặc up "
                        "tay trong trình duyệt."
                    )
                page.wait_for_timeout(2000)
                continue
            if selfie_path is None and not selfie_manual_warned:
                _status(
                    "Meta bắt up ảnh selfie mà chưa có file selfie "
                    "đã lưu (ô Ảnh selfie ở tab Meta) — up tay "
                    "trong cửa sổ Chromium."
                )
                selfie_manual_warned = True
            # Bấm nút xác nhận — nút chỉ hiện sau khi ảnh tải lên
            # (hoặc sau khi người dùng up tay), nên thử lại ở các
            # lần lặp sau.
            clicked = _meta_click_button(
                page, ("Continue", "Confirm", "Submit")
            )
            if clicked:
                _status(f"Đã bấm {clicked} sau khi up selfie.")
                page.wait_for_timeout(2000)
            else:
                page.wait_for_timeout(3000)
            continue
        detected = capsolver.detect_captcha(page)
        if detected is not None and detected["kind"] not in captcha_solved:
            if not api_key:
                # Không có key: chờ người dùng giải tay — CAPTCHA
                # đã hiện, chỉ cần đợi nó biến mất / trang chuyển.
                page.wait_for_timeout(3000)
                continue
            _status(
                f"Phát hiện CAPTCHA ({detected['kind']}) — đang gửi "
                "CapSolver giải, chờ tối đa "
                f"{capsolver.SOLVE_TIMEOUT_SECONDS} giây..."
            )
            try:
                kind = capsolver.solve_detected(
                    page, api_key, detected,
                    on_progress=lambda s: _status(
                        "Vẫn đang chờ CapSolver giải CAPTCHA "
                        f"({s}s)..."
                    ),
                )
            except (capsolver.CapSolverError, TimeoutError) as error:
                raise RuntimeError(
                    "Giải CAPTCHA qua CapSolver lỗi: "
                    f"{_short_error(error)}"
                )
            captcha_solved.add(detected["kind"])
            captcha_stuck = 0
            _status(f"Đã giải CAPTCHA ({kind}) qua CapSolver.")
            page.wait_for_timeout(1500)
            clicked = _meta_click_button(
                page, ("Continue", "Verify", "Submit", "Confirm")
            )
            if clicked:
                _status(f"Đã bấm {clicked} sau CAPTCHA.")
            page.wait_for_timeout(2000)
            continue
        if detected is not None:
            # CAPTCHA đã giải rồi mà trang vẫn đứng yên (nút
            # Continue chưa bật sau khi token vào): thử bấm lại,
            # KHÔNG giải lại.
            clicked = _meta_click_button(
                page, ("Continue", "Verify", "Submit", "Confirm")
            )
            if clicked:
                captcha_stuck = 0
                page.wait_for_timeout(2000)
                continue
            captcha_stuck += 1
            if captcha_stuck >= 6:
                _status(
                    "Đã giải CAPTCHA nhưng trang không chuyển tiếp "
                    "(nút Continue vẫn chưa bật) — hết cách xử lý."
                )
                return False
            page.wait_for_timeout(3000)
            continue
        # Không có CAPTCHA mà vẫn ở checkpoint: bấm Continue để
        # hiện CAPTCHA (màn A). Quá 3 lần không chuyển thì dừng.
        if checkpoint_clicks >= 3:
            _status(
                "Đã bấm Continue 3 lần ở trang kiểm tra nhưng trang "
                "không chuyển tiếp và không hiện CAPTCHA."
            )
            return False
        _status("Bấm Continue ở trang kiểm tra...")
        clicked = _meta_click_button(page, ("Continue",))
        if clicked:
            checkpoint_clicks += 1
            page.wait_for_timeout(2000)
            after = capsolver.detect_captcha(page)
            if after is not None:
                _status("Đã bấm Continue — CAPTCHA đã hiện, chuẩn bị giải.")
            elif not _meta_checkpoint_visible(page):
                # Qua checkpoint — vòng lặp sẽ kiểm tra tiếp trang
                # selfie (nếu có) rồi mới kết luận.
                _status("Đã bấm Continue — đã qua trang kiểm tra.")
            else:
                _status(
                    "Đã bấm Continue nhưng trang chưa chuyển — "
                    "CAPTCHA chưa được giải nên Meta chưa cho qua."
                )
            continue
        page.wait_for_timeout(3000)
    _status(
        "Hết giờ chờ ở các bước xác minh của Meta "
        f"({timeout_seconds // 60} phút) mà chưa qua được."
    )
    return False


def _try_fill_profile_form(page, timeout_ms=20000):
    """Cố điền form hồ sơ sau khi OTP đã xác nhận qua API: mở lại
    trang để app hiện form, điền ngày sinh (+ tên nếu hỏi). Trả
    ngày sinh đã điền khi xong, None khi form không hiện hoặc điền
    lỗi (lúc đó luồng API gửi register-completion mà không cần
    form). Không ném lỗi.

    KHÔNG DÙNG NỮA trong luồng API (từ 2026-11-12): tải lại trang
    ở bước này làm mất trạng thái luồng completion_required trong
    bộ nhớ của app — tài khoản chưa có phiên nên trang khởi động
    lại như chưa đăng nhập và chỉ còn khung đăng nhập, form hồ sơ
    không hiện để mà điền. Giữ hàm lại để khỏi vỡ code/test cũ
    đang tham chiếu tới nó."""
    try:
        page.goto(
            SIGNUP_URL,
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )
    except Exception as error:
        _status(
            "Không mở lại được trang để điền hồ sơ "
            f"({_short_error(error)}) — gửi API luôn."
        )
        return None
    try:
        return _fill_profile(page, timeout_ms=timeout_ms)
    except Exception as error:
        _status(
            "Không điền được form hồ sơ "
            f"({_short_error(error)}) — gửi API luôn."
        )
        return None


def _on_facebook(page):
    """Trang hiện tại có phải facebook.com không."""
    try:
        host = (urllib.parse.urlparse(page.url).hostname or "").lower()
    except Exception:
        return False
    return host == "facebook.com" or host.endswith(".facebook.com")


def _muse_request_blocked(page):
    """Form email bị Muse từ chối gửi OTP trên IP này.

    Hai câu trên form email đều bỏ IP, không chờ mã:
    'We couldn't complete that request. Try again.' và
    'Too many attempts. Try again later.'
    'Too many failed attempts' ở bước thẻ là câu khác: tải lại
    trang rồi điền lại đúng thẻ, không đổi proxy. Câu đó không
    chứa cụm 'too many attempts'.
    Trả về 'request', 'attempts', hoặc chuỗi rỗng.
    """
    try:
        text = page.locator("body").inner_text(timeout=2000).lower()
    except Exception:
        return ""
    text = text.replace("\u2019", "'").replace("\u2018", "'")
    if "couldn't complete that request" in text:
        return "request"
    if "too many attempts" in text:
        return "attempts"
    return ""


def _blocked_request_label(kind):
    if kind == "attempts":
        return "Too many attempts. Try again later."
    return "We couldn't complete that request"


class _NeedFreshBrowser(RuntimeError):
    """Đăng nhập lại gặp lỗi yêu cầu: đóng trình duyệt, mở cái mới."""


class _ExistingAccountError(RuntimeError):
    """Raised in --gmail-new-only mode when the email already has a Meta account."""


def _reject_blocked_request_proxy(page):
    """IP bị Muse từ chối yêu cầu thì bỏ proxy luôn.

    Không chờ OTP trên cùng IP. In PROXY_BURN để app chính đưa
    proxy vào kho lỗi và chuyển sang proxy kế.
    """
    kind = _muse_request_blocked(page)
    if not kind:
        return
    _status(
        "PROXY_BURN: Muse báo "
        f"'{_blocked_request_label(kind)}' "
        "— bỏ proxy này, đổi sang proxy khác."
    )
    raise RuntimeError(
        "Muse từ chối gửi OTP trên IP này. "
        "Đã bỏ proxy, đổi sang proxy khác."
    )


def _reject_blocked_request_browser(page):
    """Đăng nhập lại lấy cookie: lỗi này thì bỏ trình duyệt hiện tại.

    Không chờ OTP trên cửa sổ đang đứng. Người gọi đóng cửa sổ
    và mở một trình duyệt mới cho cùng mail.
    """
    kind = _muse_request_blocked(page)
    if not kind:
        return
    _status(
        f"Muse báo '{_blocked_request_label(kind)}' — "
        "đóng trình duyệt này và mở trình duyệt mới."
    )
    raise _NeedFreshBrowser(
        "Muse báo không hoàn tất được yêu cầu. "
        "Đóng trình duyệt này và mở trình duyệt mới."
    )


def _reject_facebook_proxy(page):
    """Proxy nào đẩy sang facebook.com thì bỏ proxy đó luôn.

    Không điền form "Log into Facebook", không mở lại Muse
    trên cùng proxy. In PROXY_FACEBOOK để app chính đưa proxy
    vào kho lỗi và không dùng lại. Rồi dừng lượt này.
    """
    if not _on_facebook(page):
        return
    _status(
        "PROXY_FACEBOOK: proxy này đẩy sang Facebook "
        "(facebook.com) — bỏ proxy, không dùng lại."
    )
    raise RuntimeError(
        "Proxy này đẩy sang Facebook. Đã bỏ proxy, "
        "không đăng nhập trên facebook.com."
    )


def _try_again_failure(text):
    """Hộp thoại chỉ có 'Something went wrong' và nút Try again.

    Khác hộp 'We're having trouble completing your request'
    (hộp đó có nút OK và được xử lý riêng).
    """
    lowered = (
        (text or "")
        .lower()
        .replace("\u2019", "'")
        .replace("\u2018", "'")
    )
    if "something went wrong" not in lowered:
        return False
    if "try again" not in lowered:
        return False
    if "having trouble completing your request" in lowered:
        return False
    return True


def _abort_if_region_or_try_again(page, body_text=None):
    """Gặp waitlist hoặc hộp Try again thì bỏ proxy ngay.

    Không bấm nút trên hai màn đó. Không tính lượt dùng thẻ —
    người gọi phải dừng trước khi ghi tài khoản thành công.
    """
    if body_text is None:
        try:
            body_text = page.locator("body").inner_text(timeout=2000)
        except Exception:
            return
    if _muse_waitlist_visible(page) or _region_waitlist_text(body_text):
        _status(
            "WAITLIST: Muse hiện Join the waitlist — bỏ proxy, "
            "không tính lượt dùng thẻ, không bấm Join waitlist."
        )
        raise RuntimeError(
            "Join the waitlist — bỏ proxy, không tính lượt thẻ."
        )
    if _try_again_failure(body_text):
        _status(
            "PROXY_BURN: Muse báo Something went wrong (Try again) "
            "— bỏ proxy, không tính lượt dùng thẻ, không bấm Try again."
        )
        raise RuntimeError(
            "Something went wrong — bỏ proxy, không tính lượt thẻ."
        )


def _region_waitlist_text(text):
    lowered = (
        (text or "")
        .lower()
        .replace("\u2019", "'")
        .replace("\u2018", "'")
    )
    return (
        "join the waitlist" in lowered
        or "join waitlist" in lowered
        or "isn't available in your country" in lowered
        or "available in your country" in lowered
    )


def _muse_waitlist_visible(page):
    """Trang "Join the waitlist" (muse.ai/access): Muse không
    mở ở khu vực của IP này."""
    try:
        url = (page.url or "").lower()
    except Exception:
        url = ""
    if "muse.ai" in url:
        path = url.split("muse.ai", 1)[-1]
        path = path.split("?", 1)[0].split("#", 1)[0].rstrip("/")
        # Đúng trang waitlist (muse.ai/access). Không tính
        # /access/disclosure — đó là cổng "Get started".
        if path == "/access":
            return True
    try:
        text = page.locator("body").inner_text(timeout=2000).lower()
    except Exception:
        return False
    return (
        "join the waitlist" in text
        or "join waitlist" in text
        or "isn't available in your country" in text
        or "isn’t available in your country" in text
        or "available in your country" in text
    )


def _raise_if_muse_waitlist(page):
    """Gặp "Join the waitlist" thì đóng trình duyệt này.

    Không bấm Join waitlist. App chính bỏ tài khoản này và
    bỏ proxy vừa dùng, không chạy lại tài khoản đó.
    """
    if not _muse_waitlist_visible(page):
        return
    _status(
        "WAITLIST: Muse hiện Join the waitlist — bỏ tài khoản "
        "này, bỏ proxy này, đóng trình duyệt."
    )
    raise RuntimeError(
        "Join the waitlist — bỏ tài khoản, bỏ proxy."
    )


def _muse_email_locator(page):
    """Ô email của form đăng nhập Muse, kể cả nhãn nổi.

    Trang dùng label "Mobile number or email", không phải lúc
    nào cũng là placeholder. Tìm trên trang và trong khung nhúng.
    """
    frames = [page]
    extra = getattr(page, "frames", None)
    if extra:
        try:
            frames = list(extra) or frames
        except Exception:
            frames = [page]
    for frame in frames:
        finders = []
        placeholder = getattr(frame, "get_by_placeholder", None)
        label = getattr(frame, "get_by_label", None)
        role = getattr(frame, "get_by_role", None)
        if placeholder is not None:
            finders.append(placeholder("Mobile number or email"))
        if label is not None:
            try:
                finders.append(label("Mobile number or email"))
            except Exception:
                pass
        if role is not None:
            finders.append(
                role("textbox", name="Mobile number or email")
            )
        for locator in finders:
            if _locator_visible(locator):
                return locator
        css = getattr(frame, "locator", None)
        if css is not None:
            try:
                box = css(
                    'input[placeholder*="Mobile number or email" i]'
                )
            except Exception:
                box = None
            if box is not None and _locator_visible(box):
                return box
    return None


def _trang_da_co_form_email(page):
    """Trang chủ Muse đã hiện sẵn form, không cần bấm Log in góc trên.

    Màn đúng là tiêu đề "Log in or create an account" cùng ô
    "Mobile number or email" và nút Continue. Nút Log in xanh
    ở góc phải là nút khác — bấm nó thì rời form này.
    """
    text = getattr(page, "get_by_text", None)
    if text is None:
        return False
    try:
        heading = text("Log in or create an account", exact=True)
    except TypeError:
        try:
            heading = text("Log in or create an account")
        except Exception:
            return False
    except Exception:
        return False
    return _locator_visible(heading)


def _click_muse_login(page):
    """Bấm lối vào đăng nhập: nút hoặc liên kết Log in."""
    role = getattr(page, "get_by_role", None)
    if role is None:
        return False
    for kind in ("button", "link"):
        try:
            locator = role(kind, name="Log in", exact=True)
        except TypeError:
            try:
                locator = role(kind, name="Log in")
            except Exception:
                continue
        except Exception:
            continue
        if _locator_visible(locator) and _locator_enabled(locator):
            _click_when_ready(page, locator, "Log in")
            return True
    return False


_BLUE_CONTINUE_READY_JS = r"""
() => {
  const norm = (value) => (value || "").replace(/\s+/g, " ").trim().toLowerCase();
  const visible = (el) => {
    if (!el) return false;
    const box = el.getBoundingClientRect();
    const style = window.getComputedStyle(el);
    return box.width > 8 && box.height > 8
      && style.visibility !== "hidden"
      && style.display !== "none"
      && parseFloat(style.opacity || "1") > 0.5;
  };
  const isBlueBg = (el) => {
    if (!el) return false;
    const bg = window.getComputedStyle(el).backgroundColor || "";
    const m = bg.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d.]+))?\s*\)/i);
    if (!m) return false;
    const r = Number(m[1]), g = Number(m[2]), b = Number(m[3]);
    const a = m[4] === undefined ? 1 : Number(m[4]);
    return a > 0.5 && b >= 120 && b > r + 40 && b > g + 15;
  };
  const hasBlueVisual = (btn) => {
    if (isBlueBg(btn)) return true;
    let p = btn.parentElement;
    for (let i = 0; i < 2 && p; i++, p = p.parentElement) {
      if (isBlueBg(p)) return true;
    }
    for (const child of btn.querySelectorAll("*")) {
      if (isBlueBg(child)) return true;
    }
    return false;
  };
  const buttons = [...document.querySelectorAll("button, [role='button']")];
  const blueContinue = buttons.find((el) => {
    if (norm(el.innerText || el.textContent) !== "continue") return false;
    if (!visible(el)) return false;
    const box = el.getBoundingClientRect();
    if (box.width < 40 || box.height < 20) return false;
    if (el.disabled || el.getAttribute("aria-disabled") === "true") return false;
    return hasBlueVisual(el);
  });
  if (!blueContinue) return {ready: false, reason: "no_blue_continue"};
  const inputs = [...document.querySelectorAll("input, textarea, [role='textbox']")];
  let hit = inputs.find((el) => {
    const blob = [
      el.getAttribute("placeholder"),
      el.getAttribute("aria-label"),
      el.getAttribute("name"),
      el.id
    ].join(" ");
    return /mobile number or email/i.test(blob) && visible(el);
  });
  if (!hit) {
    const label = [...document.querySelectorAll("label, span, div, p")].find((el) => {
      return norm(el.innerText || el.textContent) === "mobile number or email" && visible(el);
    });
    if (label) {
      const root = label.closest("form, label, div") || label.parentElement;
      const cand = root && root.querySelector("input, textarea, [role='textbox']");
      if (cand && visible(cand)) hit = cand;
    }
  }
  if (!hit) return {ready: false, reason: "no_email_input"};
  return {ready: true};
}
"""

_VERIFY_MUSE_EMAIL_JS = r"""
(email) => {
  const norm = (value) => (value || "").replace(/\s+/g, " ").trim().toLowerCase();
  const inputs = [...document.querySelectorAll("input, textarea, [role='textbox']")];
  for (const el of inputs) {
    const val = el.value !== undefined ? el.value : (el.innerText || el.textContent || "");
    if (norm(val) === norm(email)) return true;
  }
  return false;
}
"""

_FILL_MUSE_EMAIL_JS = r"""
(email) => {
  const norm = (value) => (value || "").replace(/\s+/g, " ").trim().toLowerCase();
  const visible = (el) => {
    if (!el) return false;
    const box = el.getBoundingClientRect();
    const style = window.getComputedStyle(el);
    return box.width > 8 && box.height > 8
      && style.visibility !== "hidden" && style.display !== "none";
  };
  const inputs = [...document.querySelectorAll("input, textarea, [role='textbox']")];
  let hit = inputs.find((el) => {
    const blob = [
      el.getAttribute("placeholder"),
      el.getAttribute("aria-label"),
      el.getAttribute("name"),
      el.id
    ].join(" ");
    return /mobile number or email/i.test(blob);
  });
  if (!hit) {
    const label = [...document.querySelectorAll("label, span, div, p")].find((el) => {
      return norm(el.innerText || el.textContent) === "mobile number or email" && visible(el);
    });
    if (label) {
      label.click();
      const root = label.closest("form, label, div") || label.parentElement;
      hit = root && root.querySelector("input, textarea, [role='textbox']");
    }
  }
  if (!hit || !visible(hit)) return {ok: false};
  hit.focus();
  const owner = hit instanceof HTMLTextAreaElement
    ? HTMLTextAreaElement.prototype
    : HTMLInputElement.prototype;
  const desc = Object.getOwnPropertyDescriptor(owner, "value");
  if (desc && desc.set) desc.set.call(hit, email);
  else hit.value = email;
  hit.dispatchEvent(new Event("input", {bubbles: true}));
  hit.dispatchEvent(new Event("change", {bubbles: true}));
  return {ok: norm(hit.value) === norm(email)};
}
"""


def _mark_continue_button(page):
    """Đánh dấu nút Continue của form email, không phải nút khác."""
    try:
        marked = page.evaluate(
            """() => {
              const norm = (value) => (value || "").replace(/\\s+/g, " ").trim().toLowerCase();
              const visible = (el) => {
                if (!el) return false;
                const box = el.getBoundingClientRect();
                const style = window.getComputedStyle(el);
                return box.width > 8 && box.height > 8
                  && style.visibility !== "hidden" && style.display !== "none";
              };
              const candidates = [...document.querySelectorAll("button, [role='button']")].filter((el) => {
                return norm(el.innerText || el.textContent) === "continue";
              });
              const button = candidates.find((el) => visible(el) && !el.disabled) || candidates[0];
              if (!button) return false;
              button.setAttribute("data-muse-email-continue", "1");
              return true;
            }"""
        )
    except Exception:
        return None
    if not marked:
        return None
    return page.locator("[data-muse-email-continue='1']")


_PAGES_GIU_FORM = set()


def _giu_form_dang_nhap_muse(page):
    """Giữ form email trên trang chủ muse.ai.

    Trình duyệt mở https://muse.ai/ thì host này nhận HTTP 307
    sang auth.muse.ai/aymh/. Trang đó chỉ còn câu "Not Logged In
    / Please log in to see this page", không có ô email. Lời gọi
    không mang header điều hướng của trình duyệt thì trả về đúng
    form. Thay nội dung trang chủ bằng form đó.
    """
    if id(page) in _PAGES_GIU_FORM:
        return
    route = getattr(page, "route", None)
    if route is None:
        return
    logged = {"done": False}

    def handle(request_route):
        try:
            req = request_route.request
            parsed = urllib.parse.urlparse(req.url)
            host = (parsed.hostname or "").lower()
            path = parsed.path or "/"
            if (
                getattr(req, "resource_type", "") == "document"
                and host in ("muse.ai", "www.muse.ai")
                and path == "/"
            ):
                if not logged["done"]:
                    logged["done"] = True
                    _status(
                        "muse.ai đẩy sang trang Not Logged In — "
                        "giữ form email trên trang chủ."
                    )
                response = request_route.fetch()
                request_route.fulfill(response=response)
                return
        except Exception:
            pass
        try:
            request_route.continue_()
        except Exception:
            pass

    try:
        # Chỉ trang chủ. Không chặn mọi request: continue_()
        # trên POST /confirm-otp làm rơi thân request, server
        # không thấy mã và trả "Enter the security code."
        route(re.compile(r"^https://(?:www\.)?muse\.ai/?$"), handle)
    except Exception:
        return
    _PAGES_GIU_FORM.add(id(page))


def _open_signup_and_submit_email(page, email, abort_on_waitlist=False):
    """Mở trang đăng ký, chờ form HIỆN HẲN rồi mới điền email.

    Không điền ngay khi DOM vừa có ô nhập: trang qua proxy nạp
    chậm, form có thể hiện từng phần hoặc bị render lại ngay sau
    đó — điền sớm là email bị nuốt hoặc form bị thay giữa chừng.
    Điều kiện để điền: ô email đã hiển thị và nút Continue đã
    hiện VÀ đã bật (đổi sang màu sẵn sàng — nút còn xám là trang
    chưa nạp xong), cộng thêm một nhịp chờ cho form ổn định.
    Điền xong còn kiểm tra lại giá trị; bị mất thì điền lại một
    lần, vẫn mất mới báo lỗi. Trả về nút Continue để main() bấm
    sau khi chụp mốc thư cũ.
    """
    _giu_form_dang_nhap_muse(page)
    try:
        page.goto(
            SIGNUP_URL,
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )
    except Exception as error:
        # Mọi lỗi ở riêng bước mở trang đều có nghĩa là đường
        # mạng hiện tại không tải nổi muse.ai (proxy quá chậm /
        # đã chết, hoặc VPN mất kết nối ở chế độ IP máy). Dịch
        # sang một câu ngắn gọn để dòng RESULT đọc được ngay,
        # kèm dòng lỗi gốc đầu tiên.
        if DIRECT_MODE:
            detail = (
                "Không tải được trang muse.ai — mạng/VPN quá chậm "
                "hoặc mất kết nối."
            )
        else:
            detail = (
                "Không tải được trang muse.ai qua proxy — proxy quá "
                "chậm hoặc đã chết."
            )
        raise RuntimeError(
            f"{detail} ({_short_error(error)})"
        ) from error
    _reject_facebook_proxy(page)
    # Màn "Join the waitlist" có thể hiện ngay khi mở trang,
    # trước cả form email. Luôn đóng trình duyệt để đổi proxy,
    # kể cả khi người gọi không truyền abort_on_waitlist.
    _raise_if_muse_waitlist(page)
    _status(
        "Đã mở trang https://muse.ai/ — chờ nút Continue xanh hiện lên "
        "rồi mới điền email..."
    )
    # Wait until the blue Continue button is visible and enabled before filling
    # the email input; filling before hydration completes causes the page to
    # wipe the input value.
    deadline = time.monotonic() + 30
    told = False
    ready = False
    while time.monotonic() < deadline:
        if page.is_closed():
            raise RuntimeError(
                "Cửa sổ Chromium đã đóng trước khi form hiện."
            )
        _raise_if_muse_waitlist(page)
        try:
            state = page.evaluate(_BLUE_CONTINUE_READY_JS)
        except Exception:
            state = None
        if isinstance(state, dict) and state.get("ready"):
            ready = True
            break
        if not told and time.monotonic() > deadline - 22:
            told = True
            try:
                body = " ".join(
                    page.locator("body").inner_text(timeout=1500).split()
                )[:160]
            except Exception:
                body = ""
            if body:
                _status(
                    "Đang chờ nút Continue xanh sẵn sàng trước khi điền "
                    f"email. Trang đang hiện: {body}"
                )
        page.wait_for_timeout(400)
    if not ready:
        try:
            where = (page.url or "")[:120]
        except Exception:
            where = ""
        raise RuntimeError(
            "Chờ mãi không thấy nút Continue xanh và ô email của Muse.ai"
            + (f" (đang ở {where})." if where else ".")
        )
    # Settle briefly after the blue Continue button appears so late hydration
    # scripts finish before we type the email.
    page.wait_for_timeout(500)
    filled = False
    fill_deadline = max(deadline, time.monotonic() + 10)
    while time.monotonic() < fill_deadline:
        if page.is_closed():
            raise RuntimeError(
                "Cửa sổ Chromium đã đóng trước khi điền email."
            )
        _raise_if_muse_waitlist(page)
        try:
            result = page.evaluate(_FILL_MUSE_EMAIL_JS, email)
        except Exception:
            result = None
        if isinstance(result, dict) and result.get("ok"):
            # Re-verify after a short pause that the page did not clear the input.
            page.wait_for_timeout(600)
            try:
                still_there = bool(
                    page.evaluate(_VERIFY_MUSE_EMAIL_JS, email)
                )
            except Exception:
                still_there = False
            if still_there:
                filled = True
                break
            _status(
                "Ô email bị trang xoá sau khi điền — đang điền lại..."
            )
        page.wait_for_timeout(400)
    if not filled:
        try:
            where = (page.url or "")[:120]
        except Exception:
            where = ""
        raise RuntimeError(
            "Không giữ được email trong ô nhập của Muse.ai"
            + (f" (đang ở {where})." if where else ".")
        )
    _status(f"Đã điền email {email} vào form trên trang (đã xác nhận không bị xoá).")
    marked = _mark_continue_button(page)
    if marked is not None:
        return marked
    return page.get_by_role("button", name="Continue", exact=True)


def _capsolver_key():
    """CapSolver API key đã lưu (Windows Credential Manager).

    Không bao giờ in key ra log. Trả "" khi chưa lưu.
    """
    try:
        value = keyring.get_password(CAPSOLVER_SERVICE, CAPSOLVER_KEY_FIELD)
    except Exception:
        value = None
    return value or ""


def _load_selfie_path():
    """Đường dẫn ảnh selfie (app chính ghi selfie.txt).

    Trả về Path khi file tồn tại, None khi chưa chọn hoặc file
    không còn. Một ảnh dùng cho mọi tài khoản trong lượt chạy.
    """
    try:
        raw = paths.data_file("selfie.txt").read_text(
            encoding="utf-8"
        ).strip()
    except OSError:
        return None
    if not raw:
        return None
    path = Path(raw.splitlines()[0].strip())
    return path if path.is_file() else None


def _random_meta_password(length=16):
    """Mật khẩu ngẫu nhiên cho form đăng ký Meta.

    Mật khẩu này CHỈ để điền form — không lưu ở đâu cả (theo
    quyết định của chủ tool: đăng nhập Muse sau này dùng mã
    OTP qua mail, không cần mật khẩu) và không in ra log.
    """
    alphabet = string.ascii_letters + string.digits + "!@#$%^&*"
    while True:
        password = "".join(
            secrets.choice(alphabet) for _ in range(length)
        )
        if (
            any(char.islower() for char in password)
            and any(char.isupper() for char in password)
            and any(char.isdigit() for char in password)
            and any(char in "!@#$%^&*" for char in password)
        ):
            return password


def _meta_write_username(username):
    """Ghi username Meta tự sinh ra file để app chính lưu vào sheet."""
    if not username:
        return
    try:
        paths.data_file(
            f"meta_username{LANE_SUFFIX}.txt"
        ).write_text(username + "\n", encoding="utf-8")
    except OSError:
        pass


def _meta_logged_in(page):
    """Đã đăng nhập Meta AI chưa.

    Tiêu chí: đang ở meta.ai (không còn ở auth.meta.com) và
    không còn nút "Log in" — khi đăng nhập, nút này được thay
    bằng avatar/menu người dùng. Ô chat "Ask Meta AI anything..."
    KHÔNG dùng làm tín hiệu vì trang chưa đăng nhập cũng có nó.
    """
    try:
        url = page.url.lower()
    except Exception:
        return False
    if META_AUTH_HOST in url or "meta.ai" not in url:
        return False
    try:
        login = page.get_by_role("button", name="Log in", exact=True)
        if login.count() and login.first.is_visible():
            return False
    except Exception:
        pass
    return True


def _page_closed(page):
    """Cửa sổ Chromium đã đóng chưa (người dùng đóng tay / bị giết).

    Các vòng chờ của luồng Meta phải fail nhanh khi cửa sổ đã
    đóng, thay vì chờ hết 90 giây rồi báo "nút không hiện".
    """
    try:
        return page.is_closed()
    except Exception:
        return True


def _visible_candidates(locator):
    """Các phần tử khớp đang hiện + bấm được (locator đơn từng cái).

    Playwright strict mode: wait_for/is_enabled/click trên
    locator khớp NHIỀU phần tử đều lỗi ngay — trang meta.ai có
    2 nút "Log in", và các trang auth.meta.com cũng có nút trùng.
    Quét từng phần tử khớp, chỉ giữ cái visible + enabled, trả
    về locator đơn (.nth) để mọi thao tác sau không bao giờ gặp
    strict mode nữa.
    """
    try:
        count = locator.count()
    except Exception:
        return []
    found = []
    for index in range(count):
        candidate = locator.nth(index)
        try:
            if candidate.is_visible() and candidate.is_enabled():
                found.append(candidate)
        except Exception:
            continue
    return found


def _first_visible(locator):
    """Phần tử đầu tiên đang hiện + bấm được, None khi không có."""
    found = _visible_candidates(locator)
    return found[0] if found else None


def _in_viewport_candidates(page, locator):
    """Các phần tử khớp đang hiện, bấm được VÀ nằm trong khung hình.

    is_visible() của Playwright chỉ kiểm tra hộp bao + kiểu hiển
    thị — nút mobile của meta.ai nằm ngoài khung hình (off-canvas)
    vẫn "visible", bấm vào không chuyển trang (live 2026-11-13
    09:45: bấm xong chờ 45 giây không sang auth.meta.com). Lọc
    thêm bằng bounding_box() trong viewport để chỉ chọn nút thật
    sự đang hiện trên màn hình.
    """
    try:
        viewport = page.viewport_size or {"width": 1280, "height": 720}
    except Exception:
        viewport = {"width": 1280, "height": 720}
    found = []
    for candidate in _visible_candidates(locator):
        try:
            box = candidate.bounding_box()
        except Exception:
            continue
        if not box:
            continue
        if (
            box["x"] >= 0
            and box["y"] >= 0
            and box["x"] + box["width"] <= viewport["width"]
            and box["y"] + box["height"] <= viewport["height"]
        ):
            found.append(candidate)
    return found


def _first_in_viewport(page, locator):
    """Phần tử đầu tiên đang hiện trong khung hình, None khi không có."""
    found = _in_viewport_candidates(page, locator)
    return found[0] if found else None


def _meta_saved_profile_button(page):
    """Nút Use another profile, kể cả khi không phải role=button."""
    name = re.compile(r"use another profile", re.I)
    locators = []
    try:
        locators.append(page.get_by_role("button", name=name))
    except Exception:
        pass
    try:
        locators.append(page.get_by_text(name))
    except Exception:
        pass
    for locator in locators:
        target = _first_in_viewport(page, locator) or _first_visible(locator)
        if target is not None:
            return target
        try:
            count = locator.count()
        except Exception:
            continue
        for index in range(count):
            candidate = locator.nth(index)
            try:
                if candidate.is_visible():
                    return candidate
            except Exception:
                continue
    return None


def _meta_pass_saved_profile(page):
    """Màn hồ sơ có sẵn thì bấm Use another profile, không bấm Continue.

    Meta hiện avatar + username + Continue xanh khi còn nhớ một
    hồ sơ. Bấm Continue là vào hồ sơ đó. Bấm Use another profile
    để về form đăng ký. Trả về True khi đã bấm.
    """
    target = _meta_saved_profile_button(page)
    if target is None:
        return False
    _status(
        "Meta: đang nhớ một hồ sơ sẵn — bấm Use another profile."
    )
    target.click(timeout=BUTTON_TIMEOUT_MS)
    return True


def _meta_click(page, locator, label):
    """Bấm một nút của luồng Meta, chịu được nút trùng.

    Như _click_when_ready nhưng không gọi wait_for/click trên
    locator gốc (khớp nhiều phần tử là lỗi strict mode) — chờ
    tới khi có phần tử hiện + bấm được rồi bấm đúng phần tử đó.
    Ưu tiên nút đang nằm trong khung hình, fallback sang nút
    visible ngoài khung hình (nút dưới nếp gấp trang — click sẽ
    tự cuộn tới). Dùng cho các bước bắt buộc của luồng Meta
    (Continue, Confirm...), nơi nút PHẢI xuất hiện.
    """
    deadline = time.monotonic() + BUTTON_TIMEOUT_MS / 1000
    started = time.monotonic()
    announced = False
    stall = {}
    while True:
        if _page_closed(page):
            raise RuntimeError(
                "Cửa sổ Chromium đã đóng trước khi bấm được "
                f"nút {label}."
            )
        if _meta_pass_saved_profile(page):
            stall.clear()
            page.wait_for_timeout(1000)
            continue
        _meta_raise_if_blocked(page, stall)
        if not announced and time.monotonic() - started >= 5:
            announced = True
            _status(f"Meta: vẫn đang chờ nút {label}...")
        target = _first_in_viewport(page, locator) or _first_visible(
            locator
        )
        if target is not None:
            page.wait_for_timeout(UI_SETTLE_MS)
            target.click(timeout=BUTTON_TIMEOUT_MS)
            return
        if time.monotonic() >= deadline:
            raise RuntimeError(
                f"Nút {label} không hiện sau "
                f"{BUTTON_TIMEOUT_MS // 1000} giây."
            )
        page.wait_for_timeout(250)


def _meta_try_login_buttons(page, candidates):
    """Thử bấm từng nút Log in tới khi trang chuyển sang auth.meta.com.

    Trả về True khi chuyển trang thành công, False khi đã thử hết
    mà không nút nào chuyển được. Mỗi nút được 4 giây để chuyển
    trang — bấm đúng nút thì chuyển gần như ngay.
    """
    for target in candidates:
        try:
            page.wait_for_timeout(UI_SETTLE_MS)
            target.click(timeout=BUTTON_TIMEOUT_MS)
        except Exception:
            continue
        try:
            page.wait_for_url(f"**{META_AUTH_HOST}**", timeout=4000)
            return True
        except Exception:
            continue
    return False


def _meta_testid_login(page):
    """Thử bấm nút Log in theo data-testid="login-button".

    Nút Log in thật trong header meta.ai mang testid này (quan
    sát DOM 2026-11-13). Thử TỪNG nút khớp testid đang hiện +
    bấm được (không chỉ .first — phòng khi có bản mobile trùng
    testid đứng trước). Trả về True khi bấm xong trang chuyển
    sang auth.meta.com, False khi không nút nào chuyển được.
    """
    try:
        testid = page.get_by_test_id("login-button")
        count = testid.count()
    except Exception:
        return False
    for index in range(count):
        try:
            target = testid.nth(index)
            if not (target.is_visible() and target.is_enabled()):
                continue
        except Exception:
            continue
        try:
            page.wait_for_timeout(UI_SETTLE_MS)
            target.click(timeout=BUTTON_TIMEOUT_MS)
            page.wait_for_url(f"**{META_AUTH_HOST}**", timeout=4000)
            return True
        except Exception:
            continue
    return False


def _meta_click_login(page):
    """Bấm Log in ở meta.ai: thử đi thử lại tới khi chuyển trang.

    Nút Log in thật trong header có data-testid="login-button"
    (quan sát DOM 2026-11-13) — thử nó trước mỗi vòng; nếu
    testid không còn thì thử từng nút trùng tên trong khung
    hình. Bấm xong chờ chuyển sang auth.meta.com (mỗi nút 4
    giây — chuyển thật bắt đầu trong 1-2 giây).

    Vì sao phải thử lại: nút này là <button> thường, không có
    href — chuyển trang nhờ handler JS của React. Giao diện
    meta.ai hiện ra TRƯỚC khi JS hydrate xong, bấm lúc đó nút
    chưa có tác dụng (live 2026-11-13 10:08: mở trang 12 giây,
    bấm 1 nút, không chuyển). Qua proxy chậm thì hydrate càng
    lâu. Nên thử lại cả vòng tới khi hết 90 giây thay vì bỏ
    cuộc sau lần đầu — lần bấm sau khi hydrate xong mới là lần
    bấm thật.
    """
    locator = page.get_by_role("button", name="Log in", exact=True)
    deadline = time.monotonic() + BUTTON_TIMEOUT_MS / 1000
    attempts = 0
    error_reloads = 0
    stall = {}
    while time.monotonic() < deadline:
        if _page_closed(page):
            raise RuntimeError(
                "Cửa sổ Chromium đã đóng trước khi bấm được Log in."
            )
        if _meta_app_error_visible(page):
            # Lỗi ứng dụng lúc mới vào (chưa làm gì: chưa nhập
            # mail, chưa OTP) — tải lại tối đa 5 lần (chủ trương
            # 2026-11-13 16:17), hết 5 lần vẫn lỗi thì bỏ tài
            # khoản này.
            if error_reloads >= _META_RELOADS_BEFORE_SELFIE:
                raise RuntimeError(
                    "Trang meta.ai lỗi ứng dụng (Application Error) "
                    "ngay lúc mới vào — đã tải lại "
                    f"{_META_RELOADS_BEFORE_SELFIE} lần mà vẫn lỗi, "
                    "bỏ tài khoản này."
                )
            error_reloads += 1
            _status(
                "Meta: vừa mở đã lỗi ứng dụng — tải lại trang "
                f"(lần {error_reloads}/{_META_RELOADS_BEFORE_SELFIE})..."
            )
            try:
                page.reload(wait_until="domcontentloaded")
            except Exception:
                pass
            page.wait_for_timeout(2000)
            stall.clear()
            continue
        if _meta_pass_saved_profile(page):
            stall.clear()
            page.wait_for_timeout(1000)
            continue
        _meta_raise_if_blocked(page, stall)
        attempts += 1
        if _meta_testid_login(page):
            break
        candidates = _in_viewport_candidates(
            page, locator
        ) or _visible_candidates(locator)
        if candidates and _meta_try_login_buttons(page, candidates):
            break
        page.wait_for_timeout(1500)
    else:
        raise RuntimeError(
            f"Đã thử Log in {attempts} lần trong "
            f"{BUTTON_TIMEOUT_MS // 1000} giây nhưng trang không "
            "chuyển sang auth.meta.com — có thể trang meta.ai "
            "chưa tải xong hoặc đã đổi bố cục."
        )
    if attempts > 1:
        _status(f"Meta: đã bấm Log in (thử lần {attempts}).")


def _meta_wait_visible(page, locator, label):
    """Chờ một phần tử của luồng Meta hiện ra, chịu được trùng.

    Như .wait_for(state="visible") nhưng không lỗi strict mode
    khi locator khớp nhiều phần tử — trả về phần tử đầu tiên
    đang hiện (tiêu đề, ô nhập...). Dùng cho các điểm chờ của
    luồng Meta.
    """
    deadline = time.monotonic() + BUTTON_TIMEOUT_MS / 1000
    announced = False
    started = time.monotonic()
    stall = {}
    while True:
        if _page_closed(page):
            raise RuntimeError(
                "Cửa sổ Chromium đã đóng trong lúc chờ "
                f"{label} hiện ra."
            )
        passed = _meta_pass_saved_profile(page)
        if passed:
            stall.clear()
            continue
        _meta_raise_if_blocked(page, stall)
        if not announced and time.monotonic() - started >= 5:
            announced = True
            _status(f"Meta: vẫn đang chờ '{label}'...")
        try:
            count = locator.count()
        except Exception:
            count = 0
        for index in range(count):
            candidate = locator.nth(index)
            try:
                if candidate.is_visible():
                    return candidate
            except Exception:
                continue
        if time.monotonic() >= deadline:
            raise RuntimeError(
                f"Không thấy {label} sau {BUTTON_TIMEOUT_MS // 1000} giây."
            )
        page.wait_for_timeout(250)


def _meta_click_button(page, names):
    """Bấm nút đầu tiên trong danh sách đang hiện và bấm được.

    Không bấm khi đang ở form nhập email đầu tiên. Nút Continue
    của form đó, bấm thêm một lần, kéo Muse về màn
    "Log in or create an account".

    Trả về tên nút đã bấm, None khi không có nút nào. Dùng cho
    các bước sau CAPTCHA/selfie — nhãn nút tiếp theo chưa biết
    chắc nên thử lần lượt. Không chờ lâu từng tên: tên nào không
    có nút hiện thì bỏ qua ngay. Ưu tiên nút trong khung hình.
    """
    if (
        _email_login_form_visible(page)
        and not _meta_checkpoint_visible(page)
    ):
        return None
    for name in names:
        button = page.get_by_role("button", name=name, exact=True)
        target = _first_in_viewport(page, button) or _first_visible(
            button
        )
        if target is None:
            continue
        try:
            page.wait_for_timeout(UI_SETTLE_MS)
            target.click(timeout=BUTTON_TIMEOUT_MS)
            return name
        except Exception:
            continue
    return None


def _meta_fill_code(page, code):
    """Điền mã xác minh vào form "Confirm your account" của Meta.

    Form Meta là một ô duy nhất (nhãn "Code"), không phải ô
    tách như Muse.ai, và KHÔNG tự gửi — phía gọi vẫn bấm
    Continue sau khi điền. Ô nhập của Meta dùng nhãn nổi
    (floating label) nên thử placeholder -> label -> textbox
    theo tên, giống ô email. Mã Meta luôn 6 số — mã lấy được
    mà không đủ 6 số thì lỗi ngay tại đây thay vì điền mã sai
    rồi kẹt 7 phút ở bước sau.
    """
    if len(code) != 6 or not code.isdigit():
        raise RuntimeError(
            f"Mã xác minh lấy được không đúng 6 số "
            f"({len(code)} ký tự) — không điền để khỏi kẹt ở "
            "form xác nhận."
        )
    for locator in (
        page.get_by_placeholder("Code", exact=True),
        page.get_by_label("Code"),
        page.get_by_role("textbox", name="Code"),
    ):
        field = _first_visible(locator)
        if field is not None:
            field.fill(code)
            return
    _fill_verification_code(page, code)


def _meta_page_stamp(page):
    """Dấu trang để biết bước đăng ký Meta còn chuyển không."""
    try:
        url = page.url or ""
    except Exception:
        url = ""
    try:
        text = page.locator("body").inner_text(timeout=2000)
    except Exception:
        text = ""
    text = " ".join(str(text).split()).lower()[:180]
    text = text.replace("\u2019", "'").replace("\u2018", "'")
    return (url, text)


def _meta_raise_if_blocked(page, stall=None, stall_seconds=_META_STALL_SECONDS):
    """Trang đăng ký Meta từ chối hoặc đứng im thì bỏ proxy ngay.

    Không chờ hết giờ của bước đang đứng. Khác lỗi Application
    Error (lỗi đó vẫn tải lại trang). Không dùng cho bước thẻ
    của Muse. stall là dict {'stamp', 'since'} của vòng chờ:
    trang không đổi quá stall_seconds thì cũng bỏ proxy, để
    luồng này không ngồi lì trong khi luồng khác vẫn chạy.
    """
    _reject_facebook_proxy(page)
    stamp = _meta_page_stamp(page)
    text = stamp[1]
    blocked = (
        "having trouble completing your request" in text
        or "couldn't complete that request" in text
        or "too many attempts" in text
        or "something went wrong" in text
    )
    if blocked:
        _status(
            "PROXY_BURN: Meta báo không hoàn tất được yêu cầu "
            "trên IP này — bỏ proxy, đổi sang proxy khác."
        )
        raise RuntimeError(
            "Meta từ chối yêu cầu trên IP này. "
            "Đã bỏ proxy, đổi sang proxy khác."
        )
    if stall is None:
        return
    now = time.monotonic()
    if stall.get("stamp") != stamp:
        stall["stamp"] = stamp
        stall["since"] = now
        return
    since = stall.get("since")
    if since is None:
        stall["since"] = now
        return
    if now - since < stall_seconds:
        return
    _status(
        "PROXY_BURN: Meta đứng im không chuyển bước — "
        "bỏ proxy này, đổi sang proxy khác."
    )
    raise RuntimeError(
        "Meta đứng im ở một bước. "
        "Đã bỏ proxy, đổi sang proxy khác."
    )


def _meta_app_error_visible(page):
    """Màn hình "Application Error" của Meta (React error
    boundary, live 2026-11-13) — trang đã chết, chỉ tải lại
    mới cứu được."""
    try:
        heading = page.get_by_text("Application Error", exact=True)
        return heading.count() > 0 and heading.first.is_visible()
    except Exception:
        return False


def _meta_reload_on_app_error(page, max_reloads=3):
    """Tải lại meta.ai nếu vừa mở đã gặp màn hình "Application
    Error" (React error boundary — live 2026-11-13, lỗi ngay lúc
    mới vào trang, không phải lỗi ở bước sau). Lỗi React có thể
    xuất hiện MUỘN (vài giây sau khi trang vẽ xong, nhất là qua
    proxy chậm) nên thăm dò liên tục 6 giây mỗi lượt thay vì
    kiểm tra một lần. Quá số lần cho phép mà vẫn lỗi thì lỗi rõ.
    """
    for attempt in range(max_reloads + 1):
        deadline = time.monotonic() + 6
        error_seen = False
        while time.monotonic() < deadline:
            if _meta_app_error_visible(page):
                error_seen = True
                break
            page.wait_for_timeout(500)
        if not error_seen:
            return
        if attempt >= max_reloads:
            raise RuntimeError(
                "Trang meta.ai báo lỗi ứng dụng (Application Error) "
                f"sau {max_reloads} lần tải lại."
            )
        _status("Meta: vừa mở meta.ai đã lỗi ứng dụng — tải lại trang...")
        try:
            page.reload(wait_until="domcontentloaded")
        except Exception:
            pass


def _meta_checkpoint_visible(page):
    """Màn hình checkpoint "Confirm you're human to use your
    account" (auth.meta.com/checkpoints/..., live 2026-11-13)
    — bấm Continue thì mới hiện CAPTCHA thật."""
    try:
        heading = page.get_by_text("Confirm you're human")
        return heading.count() > 0 and heading.first.is_visible()
    except Exception:
        return False


def _verification_file_input_index(page):
    """Chỉ số (0-based) của ô file đầu tiên thuộc bối cảnh xác
    minh, None khi không có. Ô file trần trên trang (như ô đính
    kèm của khung chat Muse) không tính — tổ tiên của ô phải
    chứa chữ xác minh/selfie (đi lên tối đa 8 cấp). Ô ẩn vẫn
    tính (set_input_files đặt được vào ô ẩn). Không bao giờ ném
    lỗi."""
    try:
        index = page.evaluate("""() => {
            const markers = ["verification", "verify", "selfie",
                "upload image", "upload a photo",
                "confirm your identity"];
            const inputs = [...document.querySelectorAll(
                'input[type="file"]')];
            for (let i = 0; i < inputs.length; i++) {
                let el = inputs[i];
                for (let depth = 0; depth < 8 && el; depth++) {
                    const text = (el.innerText || "").toLowerCase();
                    if (markers.some((m) => text.includes(m))) {
                        return i;
                    }
                    el = el.parentElement;
                }
            }
            return -1;
        }""")
    except Exception:
        return None
    if isinstance(index, bool) or not isinstance(index, int):
        return None
    return index if index >= 0 else None


def _meta_selfie_page_visible(page):
    """Đang ở trang up selfie xác minh không.

    Chỉ tin khi có bối cảnh xác minh thật: tiêu đề "Upload a
    verification selfie" / "Upload image" đang hiện, hoặc ô file
    nằm trong vùng xác minh (tổ tiên chứa chữ xác minh/selfie),
    hoặc URL đang ở luồng xác minh. Ô file trần trên trang (như
    ô đính kèm của khung chat Muse) KHÔNG đủ làm tín hiệu — đó
    là cái làm tool up nhầm ảnh vào khung chat (2026-11-14).
    Ô file có trong DOM nhưng ẨN thì CHƯA đủ làm tín hiệu một
    mình — Meta có thể đã render sẵn bước selfie trong lúc còn
    ở bước CAPTCHA; ô ẩn chỉ được dùng lúc UP (set_input_files
    đặt được file vào ô ẩn), không dùng làm tín hiệu trang.
    Tín hiệu này giữ cho nhánh selfie không bấm nhầm nút
    Continue của bước khác (OTP, checkpoint)."""
    try:
        for label in ("Upload a verification selfie", "Upload image"):
            found = page.get_by_text(label, exact=True)
            if found.count() and found.first.is_visible():
                return True
    except Exception:
        pass
    try:
        url = (page.url or "").lower()
        in_verification_url = any(
            part in url
            for part in (
                "verification",
                "checkpoint",
                "age-verification",
                "verify",
                "onboarding",
            )
        )
    except Exception:
        in_verification_url = False
    try:
        file_input = page.locator('input[type="file"]')
        if file_input.count() and file_input.first.is_visible():
            if in_verification_url:
                return True
            if _verification_file_input_index(page) is not None:
                return True
    except Exception:
        pass
    return False


def _meta_upload_selfie(page, selfie_path):
    """Up ảnh selfie lên trang xác minh Meta.

    Chỉ đặt file vào ô file thuộc bối cảnh xác minh (xem
    _verification_file_input_index) — TUYỆT ĐỐI không đặt vào ô
    đính kèm của khung chat Muse. Đang ở giao diện chat Muse thì
    từ chối luôn. Không có ô xác minh thì bấm vùng "Upload image"
    của trang xác minh để mở hộp chọn file của hệ thống rồi đặt
    file vào đó. Trả (True, "") khi đã đặt file vào ô up (ô file
    bị ẩn vẫn đặt được — set_input_files không cần ô hiện).
    Trả (False, lý do) khi không up được — phía gọi thử lại ở
    lần lặp sau (người dùng có thể up tay trong lúc chờ).
    """
    try:
        if _is_muse_chat_ui(page):
            return (
                False,
                "đang ở giao diện chat Muse — không up ảnh vào khung chat",
            )
    except Exception:
        pass
    index = _verification_file_input_index(page)
    if index is not None:
        try:
            file_input = page.locator('input[type="file"]').nth(index)
            _status("Meta: đang up ảnh selfie...")
            file_input.set_input_files(str(selfie_path))
            return True, ""
        except Exception as error:
            return False, f"ô up file lỗi ({_short_error(error)})"
    try:
        if _is_muse_chat_ui(page):
            return False, "không thấy ô up ảnh xác minh"
        with page.expect_file_chooser(timeout=5000) as chooser_info:
            page.get_by_text("Upload image", exact=True).click(
                timeout=5000
            )
        _status("Meta: đang up ảnh selfie...")
        chooser_info.value.set_files(str(selfie_path))
        return True, ""
    except Exception:
        return False, "không thấy ô up ảnh xác minh"


# Kẹt ở checkpoint mà không phát hiện được captcha quá từng này
# giây thì ghi file chẩn đoán một lần (xem _meta_dump_captcha_state).
_CAPTCHA_DUMP_AFTER_SECONDS = 60


def _meta_dump_captcha_state(page):
    """Ghi trạng thái phát hiện CAPTCHA ra file debug.

    Dùng khi kẹt ở checkpoint mà detector không thấy captcha dù ô
    captcha hiện rõ trên màn hình (live 2026-11-13 14:05): cần biết
    widget có nằm trong document chính không (detector phải thấy)
    hay nằm trong iframe lồng/shadow DOM (detector mù — phải quét
    theo frame). Trả về tóm tắt 1 dòng để ghi log; chi tiết ghi
    vào captcha_debug.txt cùng thư mục với accounts.xlsx. Không
    bao giờ ném lỗi (chẩn đoán không được phá lượt chạy).
    """
    info = {
        "url": "",
        "iframes": [],
        "frames": [],
        "grecaptcha": "?",
        "recaptcha_div": False,
        "body": "",
    }
    try:
        info["url"] = page.url
    except Exception:
        pass
    try:
        found = page.evaluate(
            "() => ({"
            " iframes: Array.from(document.querySelectorAll('iframe'))"
            "  .map(f => f.src || ''),"
            " grecaptcha: typeof window.grecaptcha,"
            " recaptchaDiv: !!document.querySelector('.g-recaptcha'),"
            " body: (document.body ? document.body.innerText : '')"
            "  .slice(0, 300),"
            "})"
        )
        if isinstance(found, dict):
            info["iframes"] = found.get("iframes") or []
            info["grecaptcha"] = found.get("grecaptcha") or "?"
            info["recaptcha_div"] = bool(found.get("recaptchaDiv"))
            info["body"] = found.get("body") or ""
    except Exception:
        pass
    try:
        info["frames"] = [f.url for f in page.frames]
    except Exception:
        pass
    lines = [
        f"URL: {info['url']}",
        f"iframe trong document chính: {len(info['iframes'])}",
    ]
    for src in info["iframes"]:
        lines.append(f"  - {src[:200]}")
    lines.append(f"frame (page.frames): {len(info['frames'])}")
    for url in info["frames"]:
        lines.append(f"  - {url[:200]}")
    lines.append(f"window.grecaptcha: {info['grecaptcha']}")
    lines.append(
        "div .g-recaptcha: "
        f"{'có' if info['recaptcha_div'] else 'không'}"
    )
    lines.append(f"nội dung trang (300 ký tự đầu): {info['body']}")
    try:
        data_dir = Path.home() / "AppData" / "Local" / "MuseAIHelper"
        data_dir.mkdir(parents=True, exist_ok=True)
        (data_dir / "captcha_debug.txt").write_text(
            "\n".join(lines), encoding="utf-8"
        )
    except Exception:
        pass
    return (
        f"iframe chính: {len(info['iframes'])}, "
        f"frame: {len(info['frames'])}, "
        f"grecaptcha: {info['grecaptcha']}, "
        "div .g-recaptcha: "
        f"{'có' if info['recaptcha_div'] else 'không'}"
    )


def _meta_finish_after_otp(page, api_key, selfie_path):
    """Sau bước OTP: xử lý CAPTCHA + selfie rồi đợi vào tài khoản.

    Hai biến thể (quan sát tay 2026-11-13): (A) trang về màn
    hình đầu meta.ai — bấm Log in lại thì gặp CAPTCHA; (B)
    CAPTCHA hiện ngay sau OTP. Sau CAPTCHA là bước up ảnh
    selfie, rồi mới vào tài khoản. Vòng lặp thăm dò lần lượt:
    trang lỗi ứng dụng (tải lại) → đã đăng nhập chưa → có
    CAPTCHA chưa giải không (giải qua CapSolver; đã giải rồi
    thì chỉ bấm tiếp, không giải lại) → có checkpoint
    "Confirm you're human" không (bấm Continue để hiện CAPTCHA
    — tối đa 3 lần) → có ô up selfie không → có phải về trang
    chủ không (bấm Log in lại). CAPTCHA kiểm tra TRƯỚC
    checkpoint: ở màn checkpoint, ô captcha đã hiện cùng nút
    Continue, và nút này bấm được nhưng không làm gì khi chưa
    giải captcha — bấm Continue trước sẽ kẹt vòng lặp bấm mãi
    mà không bao giờ tới bước giải (live 2026-11-13 11:14).
    Hết giờ thì lỗi rõ kèm URL hiện tại để chụp màn hình bổ
    sung.
    """
    deadline = time.monotonic() + META_POST_OTP_TIMEOUT_SECONDS
    selfie_done = False
    selfie_uploaded = False
    # Đã up selfie lần nào trong lượt này chưa — quyết định tải
    # lại bền bỉ khi trang lỗi; KHÔNG reset khi tải lại (khác
    # selfie_uploaded: cờ đó reset để up lại ảnh sau khi hồi).
    selfie_ever_uploaded = False
    selfie_error_logged = False
    relogin_tried = False
    error_reloads = 0
    # Loại CAPTCHA đã giải xong: widget vẫn nằm trên trang sau
    # khi giải (ô tick đã đánh dấu) nên mỗi lần lặp đều phát
    # hiện lại — KHÔNG giải lại (tốn tiền), chỉ thử bấm tiếp.
    captcha_solved = set()
    captcha_stuck = 0
    checkpoint_clicks = 0
    checkpoint_seen_at = None
    captcha_dump_done = False
    selfie_waits = 0
    unknown_since = None
    unknown_logged = 0.0
    while time.monotonic() < deadline:
        if page.is_closed():
            raise RuntimeError(
                "Cửa sổ Chromium đã đóng trước khi xong đăng ký Meta."
            )
        if _meta_app_error_visible(page):
            # Tải lại khi trang lỗi (chủ trương 2026-11-13 16:17):
            # chưa gửi mặt thì tối đa 5 lần, gửi mặt xong thì tối
            # đa 20 lần. Tải lại làm mất trạng thái trang nên sau
            # khi đã up selfie thì up lại ảnh từ đầu (file up lại
            # không tốn gì; Meta có thể đã mất bản up trước khi
            # trang sập).
            max_reloads = (
                _META_RELOADS_AFTER_SELFIE
                if selfie_ever_uploaded
                else _META_RELOADS_BEFORE_SELFIE
            )
            if error_reloads >= max_reloads:
                raise RuntimeError(
                    "Trang Meta báo lỗi ứng dụng (Application Error) "
                    f"sau {max_reloads} lần tải lại."
                )
            error_reloads += 1
            if selfie_ever_uploaded:
                selfie_uploaded = False
                selfie_done = False
            _status(
                "Meta: trang báo lỗi ứng dụng — tải lại trang "
                f"(lần {error_reloads}/{max_reloads})..."
            )
            try:
                page.reload(wait_until="domcontentloaded")
            except Exception:
                pass
            page.wait_for_timeout(2000)
            unknown_since = None
            continue
        if _meta_pass_saved_profile(page):
            unknown_since = None
            page.wait_for_timeout(1000)
            continue
        _meta_raise_if_blocked(page)
        if _meta_logged_in(page):
            # Xác nhận lần hai sau 2 giây để loại lần đọc lúc
            # trang đang chuyển (nút Log in chưa kịp hiện lại).
            page.wait_for_timeout(2000)
            if _meta_logged_in(page):
                return
            continue
        # CAPTCHA trước checkpoint (xem docstring): ở màn
        # checkpoint, ô captcha đã hiện cùng nút Continue.
        detected = capsolver.detect_captcha(page)
        if detected is not None:
            unknown_since = None
        if detected is not None and detected["kind"] not in captcha_solved:
            # Báo TRƯỚC khi giải: bước này chờ CapSolver 10–60 giây
            # (tối đa 180 giây) mà trong lúc chờ log im lặng — nhìn
            # như đứng yên (live 2026-11-13 11:36). Dòng này + nhịp
            # 30 giây trong solve_task_full để biết tool còn làm việc.
            _status(
                f"Meta: phát hiện CAPTCHA ({detected['kind']}) — "
                "đang gửi CapSolver giải, chờ tối đa "
                f"{capsolver.SOLVE_TIMEOUT_SECONDS} giây..."
            )
            try:
                kind = capsolver.solve_detected(
                    page, api_key, detected,
                    on_progress=lambda s: _status(
                        "Meta: vẫn đang chờ CapSolver giải CAPTCHA "
                        f"({s}s)..."
                    ),
                )
            except (capsolver.CapSolverError, TimeoutError) as error:
                raise RuntimeError(
                    "Giải CAPTCHA qua CapSolver lỗi: "
                    f"{_short_error(error)}"
                )
            captcha_solved.add(detected["kind"])
            captcha_stuck = 0
            _status(f"Meta: đã giải CAPTCHA ({kind}) qua CapSolver.")
            page.wait_for_timeout(1500)
            clicked = _meta_click_button(
                page, ("Continue", "Verify", "Submit", "Confirm")
            )
            if clicked:
                _status(f"Meta: đã bấm {clicked} sau CAPTCHA.")
            page.wait_for_timeout(2000)
            continue
        if detected is not None:
            # CAPTCHA đã giải rồi mà trang vẫn đứng yên (nút
            # Continue chưa bật sau khi token vào): thử bấm lại,
            # KHÔNG giải lại. Kẹt quá lâu thì lỗi rõ thay vì chờ
            # hết 7 phút.
            clicked = _meta_click_button(
                page, ("Continue", "Verify", "Submit", "Confirm")
            )
            if clicked:
                _status(
                    f"Meta: đã bấm {clicked} sau CAPTCHA "
                    "(đã giải trước đó)."
                )
                captcha_stuck = 0
                page.wait_for_timeout(2000)
                continue
            captcha_stuck += 1
            if captcha_stuck >= 6:
                raise RuntimeError(
                    "Đã giải CAPTCHA qua CapSolver nhưng trang không "
                    "chuyển tiếp (nút Continue vẫn chưa bật) — hãy "
                    "chụp màn hình gửi lại để bổ sung cách xử lý."
                )
        if _meta_checkpoint_visible(page):
            unknown_since = None
            # Không có CAPTCHA (đã kiểm tra ở trên) mà vẫn ở
            # checkpoint: bấm Continue để hiện CAPTCHA. Bấm quá
            # 3 lần mà trang không chuyển thì lỗi rõ thay vì
            # bấm mãi tới hết 7 phút.
            if detected is None and not captcha_dump_done:
                # Kẹt ở checkpoint quá lâu mà detector không thấy
                # captcha: ghi file chẩn đoán một lần để biết
                # widget nằm ở đâu (xem _meta_dump_captcha_state).
                if checkpoint_seen_at is None:
                    checkpoint_seen_at = time.monotonic()
                elif (
                    time.monotonic() - checkpoint_seen_at
                    >= _CAPTCHA_DUMP_AFTER_SECONDS
                ):
                    captcha_dump_done = True
                    summary = _meta_dump_captcha_state(page)
                    _status(
                        "Meta: ở checkpoint quá "
                        f"{_CAPTCHA_DUMP_AFTER_SECONDS} giây mà "
                        "không phát hiện được CAPTCHA — đã ghi "
                        "captcha_debug.txt "
                        f"({summary}); gửi file đó để chẩn đoán."
                    )
            if checkpoint_clicks >= 3:
                raise RuntimeError(
                    "Đã bấm Continue 3 lần ở trang kiểm tra "
                    "'Confirm you're human' nhưng trang không "
                    "chuyển tiếp và không hiện CAPTCHA — hãy chụp "
                    "màn hình gửi lại để bổ sung cách xử lý."
                )
            _status("Meta: bấm Continue ở trang kiểm tra...")
            clicked = _meta_click_button(page, ("Continue",))
            if clicked:
                checkpoint_clicks += 1
                # Playwright bấm được vào nút chưa chắc trang đã
                # chuyển: Meta phớt lờ cú bấm khi CAPTCHA chưa
                # giải xong (live 2026-11-13 14:16 — log ghi "đã
                # bấm" mà trang đứng yên). Kiểm tra thật rồi mới
                # ghi log cho đúng.
                page.wait_for_timeout(2000)
                after = capsolver.detect_captcha(page)
                if after is not None:
                    _status(
                        "Meta: đã bấm Continue — CAPTCHA đã hiện, "
                        "chuẩn bị giải."
                    )
                elif not _meta_checkpoint_visible(page):
                    _status(
                        "Meta: đã bấm Continue — đã qua trang "
                        "kiểm tra."
                    )
                else:
                    _status(
                        "Meta: đã bấm Continue nhưng trang chưa "
                        "chuyển — CAPTCHA chưa được giải nên Meta "
                        "chưa cho qua."
                    )
                continue
            # Không bấm được Continue (nút đã biến mất) -> rơi
            # xuống kiểm tra selfie bên dưới.
        else:
            checkpoint_seen_at = None
        if not selfie_done and _meta_selfie_page_visible(page):
            unknown_since = None
            # Đang ở trang up selfie. Up file (nếu chưa up) rồi
            # bấm nút xác nhận — nút có thể hiện muộn sau khi
            # ảnh tải lên (live 2026-11-13: ảnh preview + nút
            # Continue chỉ hiện sau khi up xong), nên thử lại ở
            # các lần lặp sau thay vì bỏ qua. Nút xác nhận vẫn
            # bấm dù file do người dùng up tay (ô file có thể đã
            # biến mất khỏi DOM nhưng nút Continue vẫn hiện).
            if not selfie_uploaded:
                uploaded, reason = _meta_upload_selfie(
                    page, selfie_path
                )
                if uploaded:
                    selfie_uploaded = True
                    if not selfie_ever_uploaded:
                        # Gửi mặt xong: ngân sách tải lại mới (20
                        # lần) tính từ lúc này, không trừ các lần
                        # đã tải lại trước khi up mặt.
                        error_reloads = 0
                        selfie_ever_uploaded = True
                elif not selfie_error_logged:
                    selfie_error_logged = True
                    _status(
                        "Meta: chưa up được ảnh selfie "
                        f"({reason}) — đang chờ ô up ảnh hiện "
                        "(bạn có thể up tay trong lúc chờ)."
                    )
            page.wait_for_timeout(1500)
            clicked = _meta_click_button(
                page, ("Continue", "Confirm", "Submit")
            )
            if clicked:
                selfie_done = True
                selfie_waits = 0
                unknown_since = None
                _status(f"Meta: đã bấm {clicked} sau khi up selfie.")
                page.wait_for_timeout(2000)
            else:
                selfie_waits += 1
                if selfie_waits >= 8:
                    raise RuntimeError(
                        "Đang ở bước up ảnh selfie nhưng không bấm "
                        "được Continue — không đứng chờ hết giờ."
                    )
                page.wait_for_timeout(2000)
            continue
        if not relogin_tried:
            login = page.get_by_role("button", name="Log in", exact=True)
            candidates = _in_viewport_candidates(
                page, login
            ) or _visible_candidates(login)
            try:
                testid_present = (
                    page.get_by_test_id("login-button").count() > 0
                )
            except Exception:
                testid_present = False
            if testid_present or candidates:
                _status("Meta: trang về màn hình đầu — bấm Log in lại...")
                if _meta_testid_login(page) or _meta_try_login_buttons(
                    page, candidates
                ):
                    relogin_tried = True
                    _status(
                        "Meta: đã bấm Log in lại — đang tới trang "
                        "kiểm tra 'Confirm you're human'..."
                    )
                else:
                    _status(
                        "Meta: bấm Log in lại chưa chuyển trang — "
                        "thử lại ở vòng sau."
                    )
                page.wait_for_timeout(2000)
                unknown_since = None
                continue
        now = time.monotonic()
        if unknown_since is None:
            unknown_since = now
        elif now - unknown_since >= 45:
            raise RuntimeError(
                "Meta đứng ở màn hình không thuộc các bước đăng ký "
                f"(URL hiện tại: {page.url[:120]})."
            )
        if now - unknown_logged >= 15:
            unknown_logged = now
            _status(
                "Meta: chưa nhận ra bước hiện tại — "
                f"URL {page.url[:80]}"
            )
        page.wait_for_timeout(3000)
    raise RuntimeError(
        "Hết "
        f"{META_POST_OTP_TIMEOUT_SECONDS // 60} phút sau bước OTP mà "
        "chưa vào được tài khoản Meta "
        f"(URL hiện tại: {page.url[:120]})."
    )


def _meta_find_email_field(page):
    """Tìm ô nhập email ở auth.meta.com (nhiều cách định vị).

    Ô email của Meta dùng nhãn nổi (floating label): chữ
    "Mobile number or email" là <label> nằm phía trên ô nhập,
    không phải thuộc tính placeholder của <input> — chỉ tìm
    bằng placeholder thì không thấy gì dù form đã hiện (live
    2026-11-13 10:20: qua được form mà tool không điền mail).
    Thử lần lượt placeholder -> label -> textbox theo tên; trả
    về locator đơn đầu tiên hiện ra, None khi không có ô nào.
    """
    for locator in (
        page.get_by_placeholder("Mobile number or email"),
        page.get_by_label("Mobile number or email"),
        page.get_by_role("textbox", name="Mobile number or email"),
    ):
        found = _first_visible(locator)
        if found is not None:
            return found
    return None


def _meta_wait_email_field(page):
    """Chờ ô nhập email ở auth.meta.com hiện ra rồi trả về nó."""
    deadline = time.monotonic() + BUTTON_TIMEOUT_MS / 1000
    started = time.monotonic()
    announced = False
    stall = {}
    while True:
        if _page_closed(page):
            raise RuntimeError(
                "Cửa sổ Chromium đã đóng trong lúc chờ ô email."
            )
        if _meta_pass_saved_profile(page):
            stall.clear()
            page.wait_for_timeout(1000)
            continue
        _meta_raise_if_blocked(page, stall)
        if not announced and time.monotonic() - started >= 5:
            announced = True
            _status("Meta: vẫn đang chờ ô email...")
        found = _meta_find_email_field(page)
        if found is not None:
            return found
        if time.monotonic() >= deadline:
            raise RuntimeError(
                "Không thấy ô Mobile number or email sau "
                f"{BUTTON_TIMEOUT_MS // 1000} giây."
            )
        page.wait_for_timeout(250)


def _meta_pick_email_signup(page):
    """Vào form nhập email ở auth.meta.com (2 biến thể).

    Sau khi bấm Log in, auth.meta.com có 2 dạng: (A) màn hình
    chọn phương thức — phải bấm "Use mobile number or email"
    (quan sát tay 2026-11-13); (B) vào thẳng form "What's your
    mobile number or email?" (live 2026-11-13 10:20 — không có
    màn hình chọn). Chờ tới khi một trong hai hiện ra: thấy ô
    email thì khỏi bấm chọn, thấy nút chọn thì bấm. Lỗi rõ ràng
    nếu 30 giây không thấy bên nào.
    """
    chooser = page.get_by_text("Use mobile number or email", exact=True)
    deadline = time.monotonic() + 30
    stall = {}
    while True:
        if _page_closed(page):
            raise RuntimeError(
                "Cửa sổ Chromium đã đóng trước khi vào form email."
            )
        if _meta_pass_saved_profile(page):
            stall.clear()
            page.wait_for_timeout(1000)
            continue
        _meta_raise_if_blocked(page, stall)
        if _meta_find_email_field(page) is not None:
            return
        if _first_visible(chooser) is not None:
            _meta_click(page, chooser, "Use mobile number or email")
            return
        if time.monotonic() >= deadline:
            raise RuntimeError(
                "Trang auth.meta.com không hiện form email hay nút "
                "chọn đăng ký bằng email sau 30 giây."
            )
        page.wait_for_timeout(250)


def _meta_click_birthday_continue(page, birth_date, meta_password):
    """Bấm Continue ở trang ngày sinh của Meta.

    Live 2026-11-13 14:26: các ô ngày sinh hiện đủ giá trị mà nút
    Continue vẫn tắt trong DOM (aria-disabled) — code cũ cứ chờ
    90 giây trong im lặng rồi mới lỗi. Bản này kiểm tra nút ngay:
    chưa bật thì ghi log trạng thái từng ô + mật khẩu + nút, thử
    chọn lại ngày sinh + mật khẩu một lần, vẫn tắt thì lỗi rõ kèm
    trạng thái thay vì đứng im.
    """
    for _ in range(4):
        if not _meta_pass_saved_profile(page):
            break
        page.wait_for_timeout(1000)
    if _meta_saved_profile_button(page) is not None:
        raise RuntimeError(
            "Meta vẫn hiện hồ sơ có sẵn sau khi bấm Use another profile."
        )
    for attempt in range(2):
        _meta_raise_if_blocked(page)
        button = page.get_by_role("button", name="Continue", exact=True)
        target = _first_in_viewport(page, button) or _first_visible(
            button
        )
        if target is not None:
            page.wait_for_timeout(UI_SETTLE_MS)
            target.click(timeout=BUTTON_TIMEOUT_MS)
            return
        states = []
        for label in ("Month", "Day", "Year"):
            control = page.get_by_role(
                "combobox", name=re.compile(f"^(Select )?{label}$", re.I)
            )
            try:
                shown = (
                    control.first.inner_text().strip().replace("\n", " ")
                    if control.count()
                    else "không thấy ô"
                )
            except Exception:
                shown = "không đọc được"
            states.append(f"{label}: {shown}")
        try:
            pwd = page.locator('input[type="password"]')
            if not pwd.count():
                pwd_state = "không có ô"
            elif pwd.first.input_value():
                pwd_state = "đã điền"
            else:
                pwd_state = "chưa điền"
        except Exception:
            pwd_state = "không đọc được"
        try:
            disabled = (
                button.first.get_attribute("aria-disabled")
                if button.count()
                else "không thấy nút"
            )
        except Exception:
            disabled = "không đọc được"
        _status(
            "Meta: nút Continue chưa bật sau khi điền xong "
            f"({'; '.join(states)}; mật khẩu: {pwd_state}; "
            f"aria-disabled: {disabled})."
        )
        if attempt == 0:
            _status("Meta: chọn lại ngày sinh + mật khẩu một lần...")
            _select_birth_date(page, birth_date)
            try:
                pwd_field = page.locator('input[type="password"]')
                if pwd_field.count() and meta_password:
                    pwd_field.first.fill(meta_password)
            except Exception:
                pass
            page.wait_for_timeout(1000)
            continue
        raise RuntimeError(
            "Nút Continue vẫn chưa bật sau khi điền ngày sinh + "
            "mật khẩu (xem dòng trạng thái ở trên)."
        )


def _is_page_load_error(error):
    """Lỗi tải trang ở bước page.goto mở meta.ai — cùng lớp với
    net::ERR_HTTP_RESPONSE_CODE_FAILURE trong log của chủ tool
    (2026-11-13 16:55) và HTTP ERROR 407 (lỗi xác thực proxy,
    ảnh chụp màn hình của chủ tool 2026-11-13).

    Playwright báo lỗi goto dạng "Page.goto: net::ERR_... at
    <url>" hoặc "Page.goto: Timeout ... exceeded.". Riêng 407
    có khi hiện dạng "HTTP ERROR 407" (không có mã net::ERR_)
    hoặc proxy trả thẳng response 407 mà goto không raise —
    trường hợp sau _open_meta_ai tự tạo lỗi cùng dạng để nhận
    diện. Chỉ nhận đúng lớp lỗi điều hướng này, không nhận lỗi
    khác (trang đã đóng, lỗi ứng dụng...).
    """
    first = _short_error(error)
    if "Page.goto:" not in first:
        return False
    return (
        "net::ERR_" in first
        or "407" in first
        or "ERR_PROXY_AUTH" in first
        or "Timeout" in first
        or "timeout" in first
    )


def _open_meta_ai(page):
    """Mở meta.ai, thử lại tối đa 5 lần như cũ.

    Quy tắc strike (2026-11-13, chủ tool sửa lại — "không
    phải" quy tắc bỏ proxy sau 2 lần thử): một lượt chạy
    helper mở meta.ai, thử lại tối đa 5 lần trên cùng một
    proxy. Nếu cả 5 lần đều lỗi tải trang (HTTP 407,
    ERR_HTTP_RESPONSE_CODE_FAILURE, hoặc cùng lớp lỗi điều
    hướng Page.goto) thì báo PROXY_LOAD_FAIL — lượt chạy tính
    1 strike cho proxy này. Đủ 2 strike (2 lượt chạy liên
    tiếp đều hỏng hết 5 lần) mới bỏ proxy; strike 1 thì lượt
    sau vẫn dùng đúng proxy đó. Một lần lỗi đơn lẻ không đánh
    dấu gì — chỉ khi hết cả 5 lần thử mới tính strike.
    """
    goto_error = None
    for attempt in range(_META_RELOADS_BEFORE_SELFIE + 1):
        try:
            response = page.goto(
                META_URL,
                wait_until="domcontentloaded",
                timeout=PAGE_TIMEOUT_MS,
            )
            if response is not None and response.status == 407:
                # Proxy trả 407 (Proxy Authentication Required):
                # Chromium hiện trang lỗi "HTTP ERROR 407" mà
                # goto có khi không raise — tự tạo lỗi cùng dạng
                # Page.goto để đi đúng đường thử lại / strike.
                raise RuntimeError(
                    "Page.goto: HTTP ERROR 407 at https://www.meta.ai/"
                )
            return
        except Exception as error:
            # Mở trang lần đầu lỗi (proxy sập tunnel, timeout...)
            # thì thử lại tối đa 5 lần (chủ trương 2026-11-13
            # 16:17) thay vì bỏ tài khoản ngay.
            goto_error = error
            if attempt >= _META_RELOADS_BEFORE_SELFIE:
                break
            _status(
                "Meta: mở meta.ai lỗi "
                f"({_short_error(error)}) — thử lại lần "
                f"{attempt + 1}/{_META_RELOADS_BEFORE_SELFIE}..."
            )
            page.wait_for_timeout(2000)
    if _is_page_load_error(goto_error):
        # Hết 5 lần thử đều lỗi tải trang: 1 strike cho proxy
        # này. Lượt chạy đọc tín hiệu này để đếm strike; đủ 2
        # strike mới đổi proxy + đưa vào kho lỗi.
        _status(
            "PROXY_LOAD_FAIL: mở meta.ai lỗi tải trang hết "
            f"{_META_RELOADS_BEFORE_SELFIE} lần thử "
            f"({_short_error(goto_error)}) — tính 1 strike cho "
            "proxy này (đủ 2 strike mới bỏ proxy)."
        )
        raise RuntimeError(
            "Không mở được meta.ai sau "
            f"{_META_RELOADS_BEFORE_SELFIE} lần thử lại "
            f"(lỗi tải trang: {_short_error(goto_error)}) — tính "
            "1 strike cho proxy này."
        )
    raise RuntimeError(
        "Không mở được meta.ai sau "
        f"{_META_RELOADS_BEFORE_SELFIE} lần thử lại "
        f"({_short_error(goto_error)})."
    )


def _run_meta_registration(page, email, mailbox, existing_ids):
    """Đăng ký một tài khoản Meta ở meta.ai (chế độ --meta).

    Thứ tự theo quan sát tay của chủ tool (2026-11-13):
    meta.ai -> Log in -> "Use mobile number or email" (có khi
    auth.meta.com vào thẳng form email, không có màn hình chọn)
    -> nhập temp mail -> ngày sinh (trên 18) + mật khẩu ngẫu
    nhiên (không lưu) -> giữ nguyên username tự sinh, bấm
    Confirm -> nhập mã OTP từ hộp thư -> CAPTCHA (CapSolver) +
    up ảnh selfie -> vào tài khoản. Xong tới đây thì tài khoản
    Meta đã tạo xong; app chính lưu lại (email + bí mật hộp thư
    + username) và DỪNG — không qua Muse (đăng nhập Muse là
    bước riêng sau này).
    """
    api_key = _capsolver_key()
    if not api_key:
        raise RuntimeError(
            "Chưa lưu CapSolver API key — nhập key ở app chính "
            "rồi chạy lại."
        )
    selfie_path = _load_selfie_path()
    if not selfie_path:
        raise RuntimeError(
            "Chưa chọn ảnh selfie (hoặc file ảnh không còn) — "
            "chọn lại ở app chính rồi chạy lại."
        )
    _status("Meta: đang mở meta.ai...")
    _open_meta_ai(page)
    # Không chờ 6 giây kiểm tra lỗi ứng dụng trước khi bấm nữa
    # (tốn cố định 6 giây mỗi tài khoản): _meta_click_login đã
    # kiểm tra lỗi ở đầu mỗi vòng bấm và tự tải lại khi gặp.
    _meta_click_login(page)
    _status("Meta: đang chọn đăng ký bằng email...")
    _meta_pick_email_signup(page)
    email_field = _meta_wait_email_field(page)
    email_field.fill(email)
    _meta_click(
        page,
        page.get_by_role("button", name="Continue", exact=True),
        "Continue",
    )
    _status("Meta: đang điền ngày sinh + mật khẩu...")
    _meta_wait_visible(
        page,
        page.get_by_text("Get started on Meta AI", exact=True),
        "Get started on Meta AI",
    )
    birth_date = _random_birth_date()
    _select_birth_date(page, birth_date)
    password_field = page.get_by_placeholder("Password")
    if not password_field.count():
        password_field = page.locator('input[type="password"]')
    meta_password = ""
    if password_field.count():
        meta_password = _random_meta_password()
        password_field.first.fill(meta_password)
        _status(
            "Meta: đã điền xong ngày sinh + mật khẩu, "
            "đang bấm Continue..."
        )
    else:
        # Có tài khoản Meta không hỏi mật khẩu ở bước này
        # (live 2026-11-13 14:37: form chỉ có ngày sinh,
        # Continue đã bật) — không có ô thì bỏ qua, bấm
        # Continue luôn. Code cũ chờ ô mật khẩu 45 giây dù
        # form đã đủ nên đứng im (cũng là vụ 14:26).
        _status(
            "Meta: không có ô mật khẩu — bỏ qua, "
            "đang bấm Continue..."
        )
    _meta_click_birthday_continue(page, birth_date, meta_password)
    _status("Meta: đang xác nhận tạo tài khoản...")
    _meta_wait_visible(
        page,
        page.get_by_text("Edit your Meta AI details", exact=True),
        "Edit your Meta AI details",
    )
    username = ""
    try:
        user_field = page.get_by_label("Username")
        if user_field.count():
            username = user_field.first.input_value().strip()
    except Exception:
        username = ""
    if not username:
        # Nhãn nổi không gắn với ô input: lấy ô text đầu tiên
        # đang có giá trị (ô Username tự điền, ô Name để trống).
        try:
            for index in range(page.locator("input").count()):
                candidate = page.locator("input").nth(index)
                if candidate.is_visible():
                    value = (candidate.input_value() or "").strip()
                    if value:
                        username = value
                        break
        except Exception:
            username = ""
    if username:
        _meta_write_username(username)
        _status(f"META_USERNAME: {username}")
    _meta_click(
        page,
        page.get_by_role("button", name="Confirm", exact=True),
        "Confirm",
    )
    _status(
        "Meta: đang chờ mã xác minh từ "
        f"{mailbox['provider']}..."
    )
    _meta_wait_visible(
        page,
        page.get_by_text("Confirm your account", exact=True),
        "Confirm your account",
    )
    code = _wait_for_code_from_mail(
        page, mailbox, existing_ids, watch_block=True
    )
    _status("Meta: đã nhận mã xác minh, đang điền mã...")
    _meta_fill_code(page, code)
    _meta_click(
        page,
        page.get_by_role("button", name="Continue", exact=True),
        "Continue",
    )
    _meta_finish_after_otp(page, api_key, selfie_path)
    _status("Meta: đã đăng ký xong tài khoản Meta.")


def _relogin_qua_api(page, email, mailbox, existing_ids):
    """Đăng nhập lại bằng API native, không chờ form email.

    Mở trang để có cookie, lấy CSRF qua /restart, gửi OTP và
    xác nhận mã bằng request trong trang. Trả True khi đã
    xác nhận mã và đồng bộ phiên. False thì phía gọi quay
    lại bấm form.
    """
    waterfall_id = str(uuid.uuid4())
    token = _fetch_csrf_token(page, waterfall_id)
    if not token:
        _status("Không lấy được CSRF — quay lại bấm form email.")
        return False
    token_box = {"token": token, "waterfall_id": waterfall_id}
    if not _try_send_otp_api(page, email, token_box):
        return False
    _status(
        "Đã gửi OTP qua API, đang chờ mã từ "
        f"{mailbox['provider']}..."
    )
    code = _wait_for_code_from_mail(page, mailbox, existing_ids)
    _status("Đã nhận mã, đang xác nhận qua API...")
    full = _try_confirm_otp_api_full(page, code, token_box)
    if full is None:
        _status("API xác nhận OTP không xong — quay lại bấm form.")
        return False
    _bootstrap_from_completion(
        page, full, "Đăng nhập lại qua API xong"
    )
    return True


def _run_muse_relogin(page, email, mailbox, existing_ids):
    """Đăng nhập lại một mail Muse đã có: OTP rồi lấy cookie.

    Gửi OTP bằng API native trong trang, không chờ form email.
    API không gửi được thì mới điền form và bấm Continue.
    Không nộp thẻ, không quy đổi mã mời, không tạo tài khoản
    mới. Không có cookie thì lỗi. Gặp "Join the waitlist" thì
    bỏ mail này ngay.
    """
    _giu_form_dang_nhap_muse(page)
    try:
        page.goto(
            SIGNUP_URL,
            wait_until="domcontentloaded",
            timeout=PAGE_TIMEOUT_MS,
        )
    except Exception as error:
        if DIRECT_MODE:
            detail = (
                "Không tải được trang muse.ai — mạng/VPN quá chậm "
                "hoặc mất kết nối."
            )
        else:
            detail = (
                "Không tải được trang muse.ai qua proxy — proxy quá "
                "chậm hoặc đã chết."
            )
        raise RuntimeError(
            f"{detail} ({_short_error(error)})"
        ) from error
    _reject_facebook_proxy(page)
    _raise_if_muse_waitlist(page)
    _accept_site_cookies(page)
    if not _relogin_qua_api(page, email, mailbox, existing_ids):
        continue_button = _open_signup_and_submit_email(
            page, email, abort_on_waitlist=True
        )
        _click_when_ready(page, continue_button, "Continue")
        _status(
            "Đã gửi email, đang chờ mã OTP từ "
            f"{mailbox['provider']}..."
        )
        code = _wait_for_verification_code(
            page, mailbox, existing_ids, reject_blocked="browser"
        )
        _status("Đã nhận mã OTP, đang điền...")
        _fill_verification_code(page, code)
        page.wait_for_timeout(UI_SETTLE_MS)
        _submit_meta_login_code(page)
    link_clicked = False
    deadline = time.monotonic() + 90
    while time.monotonic() < deadline:
        if page.is_closed():
            raise RuntimeError(
                "Cửa sổ Chromium đã đóng trước khi lấy được cookie."
            )
        _reject_facebook_proxy(page)
        _raise_if_muse_waitlist(page)
        _accept_site_cookies(page)
        if link_clicked and _meta_account_link_screen(page) is not None:
            page.wait_for_timeout(1000)
            continue
        link = _handle_meta_account_link(
            page, email, allow_create_new=False
        )
        if link == "stop":
            raise RuntimeError(
                "Màn liên kết Meta không khớp mail cần đăng nhập "
                "— không bấm Continue, không lấy cookie."
            )
        if link == "continue":
            link_clicked = True
        if _disclosure_gate(page):
            _click_get_started(page)
            page.wait_for_timeout(1000)
            continue
        # Chỉ lấy khi đã vào chat và cookie có hatch_sess, đúng
        # dạng header Cookie của request muse.ai lúc đang chat.
        # Hết giờ mà chưa đủ hai điều đó thì không ghi gì.
        if _relogin_chat_ready(page):
            page.wait_for_timeout(1500)
            if _relogin_chat_ready(page):
                break
        elif _card_form_visible(page):
            raise RuntimeError(
                "Đăng nhập xong Muse đòi nhập thẻ — tab đăng nhập "
                "lại không nộp thẻ."
            )
        page.wait_for_timeout(1000)
    else:
        raise RuntimeError(
            "Chưa vào được trang chat, hoặc cookie không có "
            "hatch_sess — không ghi cookie này."
        )
    cookie = _hatch_session_cookie(page)
    if not cookie or not _relogin_chat_ready(page):
        raise RuntimeError(
            "Chưa vào được trang chat, hoặc cookie không có "
            "hatch_sess — không ghi cookie này."
        )
    _verify_muse_account(page, email)
    cookie = _hatch_session_cookie(page)
    if not cookie:
        raise RuntimeError(
            "Sau khi vào chat vẫn không có hatch_sess — "
            "không ghi cookie này."
        )
    _status(f"SESSION_COOKIE: {cookie}")
    _status(
        "Đã vào chat và lấy cookie phiên có hatch_sess."
    )


def main():
    global LANE_SUFFIX, DIRECT_MODE
    if len(sys.argv) < 2:
        raise ValueError("Thiếu địa chỉ email cần điền.")
    email = sys.argv[1]
    flags = sys.argv[2:]
    auto = "--auto" in flags
    # --meta: đăng ký tài khoản Meta ở meta.ai thay vì đăng ký
    # Muse.ai (app chính chạy với nút "Đăng kí Meta" riêng).
    meta = "--meta" in flags
    # --muse-login: đăng nhập Muse bằng tài khoản Meta đã đăng ký
    # (email lấy từ file Excel Meta người dùng chọn ở tab Meta)
    # thay vì tạo tài khoản Muse mới. OTP vẫn gửi về hộp thư của
    # mail đó; từ bước nhập thẻ trở đi giữ nguyên như đăng ký.
    muse_login = "--muse-login" in flags
    # --relogin: đăng nhập lại mail Muse đã có, chỉ lấy OTP và
    # cookie. Không nộp thẻ, không mã mời.
    relogin = "--relogin" in flags
    # --headless: vẫn chạy Chromium, không hiện cửa sổ.
    headless = "--headless" in flags
    # --gmail-new-only: isolated Gmail mode — accept only newly created Meta
    # accounts ('Confirm your email for your new Meta account'), reject login
    # OTPs ('Use code ... to log in'), and harvest own invite before redeeming.
    gmail_new_only = "--gmail-new-only" in flags
    # --card <id>: id kho của thẻ đã giữ chỗ cho tài khoản này
    # (coordinator truyền khi chạy nhiều luồng; id dạng
    # card-<hex>, không phải số thẻ, không trùng với số luồng).
    card_id = ""
    for i, arg in enumerate(flags):
        if arg == "--card" and i + 1 < len(flags):
            card_id = flags[i + 1]
            break
    for arg in flags:
        if arg.isdigit():
            # Luồng song song: đọc đúng file proxy/redeem của luồng này.
            LANE_SUFFIX = "-" + arg
            break
    try:
        from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
        from playwright.sync_api import sync_playwright
    except ImportError as error:
        detail = (
            "Cài các gói phụ thuộc và Chromium bằng lệnh:\n"
            "`py -m pip install -r requirements.txt`\n"
            "`py -m playwright install chromium`\n\n"
            f"{error}"
        )
        if auto:
            _status(f"RESULT: FAIL Thiếu Playwright. {error}")
            sys.exit(1)
        _show_error("Thiếu Playwright", detail)
        return

    proxy = _load_proxy()
    if not proxy:
        detail = (
            "Chưa cấu hình proxy — tool chỉ đăng ký qua proxy hoặc "
            "qua IP máy (chế độ IP máy). Hãy nhập proxy trong ứng "
            "dụng, hoặc chọn chế độ IP máy rồi chạy lại."
        )
        if auto:
            _status(f"RESULT: FAIL {detail}")
            sys.exit(1)
        _show_error("Chưa cấu hình proxy", detail)
        return
    DIRECT_MODE = proxy == "DIRECT"
    if DIRECT_MODE:
        _status(
            "Chế độ IP máy (VPN): chạy trực tiếp qua IP của máy, "
            "không qua proxy."
        )

    playwright = sync_playwright().start()
    browser = None
    context = None
    page = None
    try:
        browser = playwright.chromium.launch(
            headless=headless, proxy=None if DIRECT_MODE else proxy
        )
        # Mỗi lần mở trình duyệt là context SẠCH hoàn toàn (kể cả
        # khi dùng cùng một proxy — proxy chỉ đổi IP thoát):
        # _open_clean_page tạo context mới + xoá hết cookie rồi
        # mới cho điều hướng tới trang đăng nhập. Mọi luồng đều
        # qua đây, không có đường nào bỏ qua bước dọn sạch.
        context, page = _open_clean_page(browser)
        page.set_default_timeout(PAGE_TIMEOUT_MS)
        # Không kiểm tra IP thoát nữa: kho proxy do người dùng đảm
        # bảo toàn bộ là proxy US. Nếu một proxy nào đó thoát sai
        # khu vực, màn hình waitlist sau bước hồ sơ vẫn chặn lại.
        mailbox = _load_mailbox(email)
        if auto and not _mailbox_file_matches(email):
            # App chính luôn ghi mailbox.txt trước khi mở helper —
            # file thiếu/lệch email nghĩa là helper sắp đọc mã OTP
            # từ hộp thư SAI (của tài khoản khác). Dừng ngay thay
            # vì đăng nhập nhầm tài khoản cũ.
            raise RuntimeError(
                "Hộp thư của tài khoản này chưa được app chính ghi "
                "đúng (mailbox.txt thiếu hoặc lệch email) — dừng "
                "lại thay vì đọc mã OTP từ hộp thư sai."
            )
        existing_ids = None
        for _attempt in range(3):
            try:
                existing_ids = _get_message_ids(mailbox)
                break
            except Exception:
                time.sleep(2)
        if existing_ids is None:
            # Hộp thư mới luôn trống; không lấy được danh sách thư
            # cũ thì dùng tập rỗng làm mốc, đừng chặn cả lượt đăng
            # ký — nhưng hộp thư đã khớp email ở trên nên mã cũ
            # (nếu có) cũng chỉ là của đúng tài khoản này.
            _status(
                "Không lấy được danh sách thư cũ sau 3 lần thử — "
                "dùng tập rỗng làm mốc."
            )
            existing_ids = set()
        if relogin:
            # Form email báo không hoàn tất được yêu cầu thì đóng
            # cửa sổ đang đứng và mở trình duyệt mới cho cùng mail.
            # Tối đa 2 lần mở lại; vẫn lỗi thì bỏ mail này.
            fresh_left = 2
            while True:
                try:
                    _run_muse_relogin(page, email, mailbox, existing_ids)
                    break
                except _NeedFreshBrowser:
                    if fresh_left <= 0:
                        raise RuntimeError(
                            "Muse vẫn báo không hoàn tất được yêu cầu "
                            "sau khi mở trình duyệt mới — bỏ mail này."
                        )
                    fresh_left -= 1
                    _status(
                        "Đóng trình duyệt này, mở trình duyệt mới "
                        "để đăng nhập lại cùng mail."
                    )
                    try:
                        context.close()
                    except Exception:
                        pass
                    try:
                        browser.close()
                    except Exception:
                        pass
                    browser = playwright.chromium.launch(
                        headless=headless,
                        proxy=None if DIRECT_MODE else proxy,
                    )
                    context, page = _open_clean_page(browser)
                    page.set_default_timeout(PAGE_TIMEOUT_MS)
                    try:
                        existing_ids = _get_message_ids(mailbox)
                    except Exception:
                        pass
            if auto:
                _status("RESULT: SUCCESS")
            else:
                page.wait_for_event("close")
            return
        if meta:
            # Chế độ đăng ký Meta: chạy xong luồng Meta thì dừng —
            # không qua Muse. Lỗi ở bước nào thì khối except bên
            # ngoài xử lý như luồng Muse (RESULT: FAIL + exit 1
            # khi chạy tự động). return trong try vẫn chạy finally
            # (đóng trình duyệt) như thường.
            _run_meta_registration(page, email, mailbox, existing_ids)
            if auto:
                _status("RESULT: META_OK")
            else:
                page.wait_for_event("close")
            return
        # Đường API (TẮT mặc định — xem USE_NATIVE_AUTH_API):
        # API thay nút bấm, form vẫn điền như cũ: điền form email
        # trước rồi gửi OTP qua API; xác nhận mã qua API; rồi gửi
        # hoàn tất hồ sơ qua API LUÔN với ngày sinh ngẫu nhiên —
        # KHÔNG mở lại trang để điền form hồ sơ trước, vì tải lại
        # lúc chưa có phiên làm mất trạng thái luồng và trang về
        # khung đăng nhập (gặp live 2026-11-12). Riêng form mã thì
        # KHÔNG điền trước được — nó tự gửi ngay khi nhập đủ số,
        # nên bước mã chỉ gọi API (form để trống); API lỗi mới
        # điền form để nó tự gửi. Mọi lệnh gọi API đều kèm CSRF
        # token lấy qua POST /restart (thiếu token server trả 403
        # csrfFailed — gặp live 2026-11-12). Hoàn tất hồ sơ xong
        # thì đồng bộ phiên web bằng form bootstrap (như trang tự
        # làm) rồi mới tới bước tiếp theo. Trục trặc ở bước nào
        # thì rơi về bấm nút DOM ở bước đó. Từ bước nhập thẻ trở
        # đi mọi thứ giữ nguyên như cũ.
        continue_button = _open_signup_and_submit_email(page, email)
        # Một UUID "waterfall" cho cả lượt thử này — trang tự sinh
        # một UUID khi bắt đầu lượt đăng ký (beginHatchAuthAttempt)
        # và gửi kèm trên /restart lẫn mọi lệnh auth sau đó.
        waterfall_id = str(uuid.uuid4())
        if not USE_NATIVE_AUTH_API:
            # Đường bấm nút: không gọi API auth, không lấy CSRF
            # token — bấm Continue ở nhánh bên dưới như cũ.
            token_box = {"token": None, "waterfall_id": waterfall_id}
            use_api = False
        else:
            token_box = {
                "token": _fetch_csrf_token(page, waterfall_id),
                "waterfall_id": waterfall_id,
            }
            if token_box["token"] is None:
                _status("Không lấy được CSRF token — dùng nút bấm.")
                use_api = False
            else:
                use_api = _try_send_otp_api(page, email, token_box)
        api_sent_otp = use_api
        tos_version = None
        requires_name = False
        login_complete = None
        if use_api:
            _status(
                "Đã gửi OTP qua API, đang chờ mã xác minh từ "
                f"{mailbox['provider']}..."
            )
            try:
                code = _wait_for_code_from_mail(
                    page, mailbox, existing_ids,
                    new_account_only=gmail_new_only,
                )
            except TimeoutError:
                _status(
                    "Chờ mã OTP qua API hết giờ — bấm Continue để "
                    "gửi lại mã rồi điền như cũ."
                )
                use_api = False
            else:
                _status("Đã nhận mã xác minh, đang xác nhận qua API...")
                if muse_login:
                    # Đăng nhập bằng tài khoản Meta đã có: confirm-otp
                    # có thể trả thẳng phiên (đi thẳng tới thẻ) hoặc
                    # vẫn yêu cầu hoàn tất hồ sơ như đăng ký mới.
                    full = _try_confirm_otp_api_full(page, code, token_box)
                    if full is None:
                        use_api = False
                    elif full.get("registration_state") == "completion_required":
                        tos = full.get("tos") or {}
                        tos_version = (
                            tos.get("content_version")
                            if isinstance(tos, dict)
                            else None
                        )
                        requires_name = bool(full.get("requires_name"))
                        if tos_version is None:
                            _status(
                                "API xác nhận OTP thiếu "
                                "tos_content_version — dùng nút bấm."
                            )
                            use_api = False
                    else:
                        login_complete = full
                else:
                    confirmed = _try_confirm_otp_api(page, code, token_box)
                    if confirmed is None:
                        use_api = False
                    else:
                        tos_version, requires_name = confirmed
        # Tài khoản đã đăng nhập sẵn qua màn liên kết tài khoản
        # Meta (bấm Continue mà email khớp rồi vào thẳng giao
        # diện chat): True khi đó — bỏ qua các bước đăng nhập
        # còn lại, không nhập lại email/mã, không chờ form thẻ.
        already_logged_in = False
        if not use_api:
            # Re-snapshot baseline only when an earlier API send-otp call
            # actually sent a code; snapshot BEFORE clicking Continue so a
            # fast-arriving Gmail/IMAP OTP is never swallowed as existing.
            if api_sent_otp:
                try:
                    existing_ids = _get_message_ids(mailbox)
                except Exception:
                    pass
            _click_when_ready(page, continue_button, "Continue")
            _status(
                "Đã gửi email, đang chờ mã xác minh từ "
                f"{mailbox['provider']}..."
            )
            code = _wait_for_verification_code(
                page, mailbox, existing_ids,
                reject_blocked=muse_login,
                new_account_only=gmail_new_only,
            )
            _status("Đã nhận mã xác minh, đang điền mã...")
            _fill_verification_code(page, code)
            page.wait_for_timeout(UI_SETTLE_MS)
            # Màn OTP của Meta (đăng nhập bằng tài khoản Meta) không
            # tự gửi — bấm "Log in" để nộp mã. Form của Muse.ai tự
            # gửi nên hàm này ở đó không làm gì.
            _submit_meta_login_code(page)
            # Form mã của Muse.ai TỰ GỬI ngay khi nhập đủ số: trang tự nhảy
            # sang bước hồ sơ mà không cần bấm Confirm. TUYỆT ĐỐI không bấm
            # nút "Confirm" nào khi form hồ sơ đã hiện mà chưa điền: nút
            # Confirm của form hồ sơ luôn bấm được, bấm ngay lúc này là gửi
            # ngày sinh MẶC ĐỊNH (ngày hôm nay — tuổi 0) và bị chặn vì dưới
            # 18 tuổi. Vì vậy: chờ form hồ sơ (cả hai biến thể) tự hiện
            # trước; chỉ khi nó không hiện mới bấm Confirm của form mã rồi
            # chờ tiếp.
            if muse_login:
                # Tài khoản Meta đã đăng ký: sau OTP có thể ra thẳng
                # bước nhập thẻ (không cần điền hồ sơ), form hồ sơ
                # (chưa hoàn tất), hoặc màn kiểm tra "Confirm you're
                # human" của Meta (auth.meta.com/checkpoints/... —
                # gặp live 2026-11-13 15:40), sau CAPTCHA có thể
                # bắt up selfie tiếp (hên xui từng tài khoản, gặp
                # live 2026-11-13 15:51). Xử lý các màn xác minh
                # trước (bấm Continue + giải CAPTCHA qua CapSolver
                # + up selfie), rồi mới xem lại màn nào hiện.
                where = _wait_for_profile_or_card(
                    page, email, timeout_ms=45000, allow_create_new=False
                )
                # Bấm Continue ở màn liên kết xong: nếu Meta bắt
                # xác minh người thật thì giải bằng CapSolver,
                # rồi gửi ảnh selfie. Xong mới tới bước thẻ.
                if where == "checkpoint":
                    _status(
                        "Meta bắt xác minh người thật — giải bằng "
                        "CapSolver, rồi tới bước thẻ."
                    )
                    _handle_login_checkpoint(page)
                    where = _wait_for_profile_or_card(
                        page, email, timeout_ms=45000,
                        allow_create_new=False,
                    )
                elif where is None:
                    # Chưa thấy thẻ. Chỉ xử lý xác minh khi màn
                    # đó thật sự hiện; không có thì chờ bước thẻ.
                    if (
                        _meta_checkpoint_visible(page)
                        or _meta_selfie_page_visible(page)
                    ):
                        _status(
                            "Meta bắt xác minh người thật — giải "
                            "bằng CapSolver, rồi tới bước thẻ."
                        )
                        _handle_login_checkpoint(page)
                    where = _wait_for_profile_or_card(
                        page, email, timeout_ms=20000,
                        allow_create_new=False,
                    )
                if where == "email-form":
                    raise RuntimeError(
                        "Trình duyệt quay về màn đăng nhập "
                        "(Mobile number or email) sau màn liên kết "
                        "Meta. Dừng lại, không bấm Continue thêm."
                    )
                if where == "chooser":
                    # Meta hiện màn chọn tài khoản mà không có
                    # email cần đăng nhập — dừng lại thay vì bấm
                    # nhầm vào tài khoản cũ đang hiện trên màn
                    # hình. Lượt sau chạy lại với phiên sạch.
                    raise RuntimeError(
                        "Meta hiện màn hình chọn tài khoản mà không "
                        "có email cần đăng nhập — dừng lại thay vì "
                        "đăng nhập nhầm tài khoản cũ."
                    )
                if where == "logged-in":
                    # Bấm Continue ở màn liên kết mà email khớp:
                    # tài khoản ĐÃ đăng nhập sẵn và vào thẳng giao
                    # diện chat — không nhập lại email/mã, không
                    # điền hồ sơ, không chờ form thẻ nữa.
                    already_logged_in = True
                    _status(
                        "Đã đăng nhập qua màn liên kết tài khoản "
                        "Meta — tài khoản đã vào được Muse, bỏ qua "
                        "các bước đăng nhập còn lại."
                    )
                elif where == "profile":
                    _status("Mã đã xác nhận, đang điền hồ sơ...")
                    _fill_profile(page)
                    finish_button = page.get_by_role(
                        "button", name="Confirm", exact=True
                    )
                    _click_when_ready(page, finish_button, "Confirm")
                elif where == "card":
                    _status(
                        "Đăng nhập xong — đã tới bước nhập thẻ, "
                        "không cần điền hồ sơ."
                    )
                else:
                    _status(
                        "Đăng nhập xong — chưa rõ màn hình tiếp theo, "
                        "để bước phân loại bên dưới quyết định."
                    )
            else:
                profile_result = _ensure_profile_form(page, email=email)
                if profile_result == "logged-in":
                    if gmail_new_only:
                        detail = (
                            "EXISTING_ACCOUNT: Tài khoản đã tồn tại sẵn "
                            "(vào thẳng giao diện, không tạo hồ sơ mới) "
                            "— bỏ qua, không lưu."
                        )
                        _status(detail)
                        raise _ExistingAccountError(detail)
                    # Đăng ký mà bấm Continue ở màn liên kết rồi
                    # vào thẳng giao diện: tài khoản đã có sẵn,
                    # không điền hồ sơ nữa.
                    already_logged_in = True
                else:
                    _status("Mã đã xác nhận, đang điền hồ sơ...")
                    _fill_profile(page)
                    finish_button = page.get_by_role(
                        "button", name="Confirm", exact=True
                    )
                    _click_when_ready(page, finish_button, "Confirm")
        else:
            # API đã xác nhận OTP: gửi hoàn tất hồ sơ qua API
            # LUÔN, không mở lại trang để điền form hồ sơ trước.
            # Lý do (gặp live 2026-11-12): ở bước này tài khoản
            # chưa có phiên — phiên chỉ được tạo khi
            # register-completion thành công (trả về redirect_to
            # + auth_meta_session). Tải lại trang lúc này làm
            # mất trạng thái luồng trong bộ nhớ của app, trang
            # khởi động lại như chưa đăng nhập và chỉ còn khung
            # đăng nhập; form hồ sơ cũng không hiện để mà điền.
            # Ngày sinh dùng ngẫu nhiên (trên 18 tuổi) như luồng
            # API ban đầu; họ tên kèm theo khi kết quả xác nhận
            # OTP báo requires_name (đúng như trang tự làm).
            if muse_login and login_complete is not None:
                # Tài khoản Meta đã đăng ký xong: confirm-otp đã trả
                # thẳng phiên, không cần hoàn tất hồ sơ.
                completion = login_complete
                completion_label = "Đăng nhập xong qua API"
            else:
                completion = _try_register_completion_api(
                    page, tos_version, token_box,
                    include_names=requires_name,
                )
                completion_label = "Đã hoàn tất hồ sơ qua API"
            if completion == REGISTRATION_BLOCKED:
                # Meta chặn tạo tài khoản trên IP này — cùng bản
                # chất với hộp thoại "Something went wrong" ở luồng
                # bấm nút: báo PROXY_BURN để lượt chạy bỏ proxy này
                # thay vì thử tiếp 50 tài khoản trên cùng một IP
                # bị chặn (gặp live 2026-11-12: 4/5 luồng cùng lúc).
                _status(
                    "PROXY_BURN: Meta chặn tạo tài khoản trên IP này "
                    "(registrationBlocked ở API hoàn tất hồ sơ)."
                )
                if DIRECT_MODE:
                    detail = (
                        "Meta báo không thể tạo tài khoản lúc này — IP "
                        "của máy (VPN) đã bị chặn; đổi server VPN "
                        "khác rồi chạy lại."
                    )
                else:
                    detail = (
                        "Meta báo không thể tạo tài khoản lúc này — IP "
                        "của proxy đang dùng đã bị chặn; đổi proxy khác."
                    )
                raise RuntimeError(detail)
            if completion is None:
                # API lỗi: KHÔNG tải lại trang — tải lại cũng về
                # khung đăng nhập và mất luôn màn hình mã/hồ sơ
                # đang mở, trong khi phân loại bên dưới vẫn chạy
                # được trên trang hiện tại.
                _status(
                    "API hoàn tất hồ sơ lỗi — giữ nguyên trang hiện "
                    "tại để kiểm tra màn hình thật."
                )
            else:
                # Hoàn tất/đăng nhập xong: đồng bộ phiên web bằng form
                # bootstrap (đúng cách trang tự làm) để trình duyệt
                # nhận cookie phiên rồi tới bước tiếp theo (thường
                # là bước nhập thẻ). Không có token phiên, hoặc gửi
                # form lỗi, thì mở thẳng redirect_to server trả về.
                _bootstrap_from_completion(
                    page, completion, completion_label
                )
        if auto:
            card_done = False
            if already_logged_in:
                # Tài khoản đã đăng nhập sẵn qua màn liên kết —
                # KHÔNG quay lại nhập email/mã, KHÔNG chờ phân
                # loại màn hình (phân loại sẽ trượt vì giao diện
                # Muse không có form thẻ). Chỉ xử lý màn xác minh
                # thật nếu nó hiện muộn, rồi tới bước thẻ NẾU
                # form thẻ hiện; không có form thẻ thì bỏ qua
                # bước thẻ, tới thẳng lấy mã mời + cookie.
                _handle_login_checkpoint(page)
                card_done = _do_card_step_if_present(page, card_id)
                if not card_done:
                    _status("CARD_SKIPPED")
                    _status(
                        "Bỏ qua bước thẻ — tài khoản đã đăng nhập "
                        "sẵn qua màn liên kết, không có form thẻ "
                        "trên màn hình; tới thẳng lấy mã mời + "
                        "cookie."
                    )
            else:
                if muse_login:
                    # Checkpoint có thể hiện muộn (sau khi bấm Confirm
                    # ở form hồ sơ) — xử lý nốt trước khi phân loại.
                    # Không có checkpoint thì hàm này trả về ngay.
                    _handle_login_checkpoint(page)
                _status(
                    "Đã đăng nhập, đang chờ màn hình tiếp theo..."
                    if muse_login
                    else "Đã gửi hồ sơ, đang chờ màn hình tiếp theo..."
                )
                outcome = _classify_after_profile(page)
                if outcome == "error":
                    _status(
                        "PROXY_BURN: Meta chặn tạo tài khoản trên IP này "
                        "('Something went wrong')."
                    )
                    if DIRECT_MODE:
                        detail = (
                            "Meta báo không thể tạo tài khoản lúc này — IP "
                            "của máy (VPN) đã bị chặn; đổi server VPN "
                            "khác rồi chạy lại."
                        )
                    else:
                        detail = (
                            "Meta báo không thể tạo tài khoản lúc này — IP "
                            "của proxy đang dùng đã bị chặn; đổi proxy khác."
                        )
                    raise RuntimeError(detail)
                if outcome == "waitlist":
                    _status(
                        "WAITLIST: IP thoát rơi vào khu vực chưa được "
                        "hỗ trợ ('Join the waitlist')."
                    )
                    if DIRECT_MODE:
                        detail = (
                            "Ra màn hình 'Join the waitlist' — Muse chưa "
                            "khả dụng ở IP hiện tại. Hãy đổi sang server "
                            "VPN US khác rồi chạy lại."
                        )
                    else:
                        detail = (
                            "Ra màn hình 'Join the waitlist' — Muse chưa khả "
                            "dụng ở IP thoát hiện tại. Hãy đổi sang proxy US "
                            "khác rồi chạy lại."
                        )
                    raise RuntimeError(detail)
                if outcome != "card":
                    step = "đăng nhập" if muse_login else "hồ sơ"
                    raise RuntimeError(
                        f"Sau {step} không ra bước nhập thẻ, cũng không ra "
                        "waitlist — bước tiếp theo chưa rõ, hãy chụp màn "
                        "hình gửi lại để bổ sung vào tool."
                    )
                card_done = _do_card_step(page, card_id)
            # Bước up ảnh nằm SAU bước nhập thẻ (sư huynh dặn
            # 2026-11-13): vào được Muse rồi thì khỏi up, chỉ
            # nhập mã và lấy mã; Muse vẫn đòi ảnh thì up như cũ.
            _handle_photo_after_card(page)
            _accept_site_cookies(page)
            if card_done:
                _status(
                    "Đã qua bước nhập thẻ — xử lý bước xác nhận cuối "
                    "để vào giao diện Muse..."
                )
                _confirm_final_step(
                    page, email=email, allow_create_new=not muse_login
                )
            # Kể cả khi bước thẻ bị bỏ qua: trang "A few things to
            # know" vẫn có thể đang mở. Bấm Get started cho tới khi qua.
            _pass_disclosure_gate(page)
            # Ảnh có thể hiện sau khi bấm nút xác nhận cuối:
            # kiểm tra lại một lần nữa trước khi chờ giao diện.
            _handle_photo_after_card(page)
            _wait_for_muse_interface(page)
            _wait_for_app_shell(page)
            _accept_site_cookies(page)
            # Xác minh tài khoản đang đăng nhập đúng email cần
            # đăng nhập TRƯỚC khi lấy mã mời + cookie và báo
            # thành công — đăng nhập nhầm tài khoản cũ thì dừng ở
            # đây, không lưu cookie/mã mời của tài khoản sai.
            _verify_muse_account(page, email)
            redeem_code = _load_redeem_code()
            if gmail_new_only:
                # Isolated Gmail mode order: harvest this new account's own
                # invite code FIRST, then redeem the previous account's code.
                own_code = _harvest_invite_code(page)
                if own_code:
                    _status(f"INVITE_CODE: {own_code}")
                    _status(
                        f"Đã lấy mã mời của tài khoản này: {own_code} — "
                        "tài khoản sau sẽ quy đổi mã này."
                    )
                else:
                    _status(
                        "Không lấy được mã mời của tài khoản này — "
                        "tài khoản sau sẽ dùng tiếp mã đang chờ hiện tại."
                    )
                if redeem_code:
                    if _redeem_invite_code(page, redeem_code):
                        _status(
                            f"Đã quy đổi mã mời {redeem_code} của luồng trước."
                        )
                    else:
                        _status(
                            f"Không quy đổi được mã mời {redeem_code} — "
                            "tài khoản vẫn được lưu; bạn có thể tự quy "
                            "đổi trong Cài đặt trong vòng 48 giờ."
                        )
            else:
                # Cả đăng ký lẫn đăng nhập Muse bằng Meta: nhập mã mời
                # của tài khoản trước (nếu có), rồi mới lấy mã của
                # chính tài khoản này cho tài khoản sau.
                if redeem_code:
                    if _redeem_invite_code(page, redeem_code):
                        _status(
                            f"Đã quy đổi mã mời {redeem_code} của tài "
                            "khoản trước."
                        )
                    else:
                        _status(
                            f"Không quy đổi được mã mời {redeem_code} — "
                            "tài khoản vẫn được lưu; bạn có thể tự quy "
                            "đổi trong Cài đặt trong vòng 48 giờ."
                        )
                own_code = _harvest_invite_code(page)
                if own_code:
                    _status(f"INVITE_CODE: {own_code}")
                    _status(
                        f"Đã lấy mã mời của tài khoản này: {own_code} — "
                        "tài khoản sau sẽ quy đổi mã này."
                    )
                else:
                    _status(
                        "Không lấy được mã mời của tài khoản này — "
                        "tài khoản sau sẽ dùng tiếp mã đang chờ hiện tại."
                    )
            cookie_header = _session_cookie_header(page)
            if cookie_header:
                _status(f"SESSION_COOKIE: {cookie_header}")
                _status(
                    "Đã vào giao diện Muse, đã lấy cookie phiên "
                    "đăng nhập — tài khoản được lưu."
                )
            else:
                _status(
                    "Đã qua bước thẻ nhưng không lấy được cookie "
                    "phiên đăng nhập nào — tài khoản vẫn được lưu, "
                    "cột cookie sẽ trống."
                )
            if muse_login:
                _status(
                    "Đăng nhập Muse bằng tài khoản Meta thành công — "
                    "tài khoản được lưu."
                )
            _status("RESULT: SUCCESS")
        else:
            page.wait_for_event("close")
    except PlaywrightTimeoutError as error:
        site = "Meta" if meta else "Muse.ai"
        detail = (
            f"Trang {site} chưa phản hồi đúng thời gian, hoặc form đã "
            f"thay đổi. {_short_error(error)}"
        )
        if auto:
            _status(f"RESULT: FAIL {detail}")
            sys.exit(1)
        _show_error(
            "Không hoàn tất được bước trình duyệt",
            detail
            + "\n\nCửa sổ Chromium vẫn được giữ nguyên để bạn kiểm tra/thử lại.",
        )
        _wait_for_browser_close(page)
    except Exception as error:
        if auto:
            _status(f"RESULT: FAIL {_short_error(error)}")
            sys.exit(1)
        _show_error(
            "Không hoàn tất được bước trình duyệt",
            "Cửa sổ Chromium vẫn được giữ nguyên để bạn kiểm tra/thử lại.\n\n"
            f"{error}",
        )
        _wait_for_browser_close(page)
    finally:
        try:
            if context is not None:
                context.close()
        except Exception:
            pass
        if browser and browser.is_connected():
            browser.close()
        playwright.stop()


def _random_birth_date():
    """Ngày sinh ngẫu nhiên với tuổi luôn trên 18.

    Chọn tuổi mục tiêu 20–45 rồi lùi về năm sinh tương ứng; dù sinh
    nhật của năm hiện tại chưa tới thì tuổi thật vẫn từ 19 trở lên.
    Ngày luôn lấy trong 1–28 để tháng nào cũng hợp lệ.
    """
    today = date.today()
    age = secrets.randbelow(26) + 20
    return date(
        today.year - age,
        secrets.randbelow(12) + 1,
        secrets.randbelow(28) + 1,
    )


def _fill_profile(page, timeout_ms=BUTTON_TIMEOUT_MS):
    """Điền form hồ sơ, trả về ngày sinh đã chọn.

    timeout_ms: thời gian chờ form hiện — luồng DOM chờ lâu
    (mặc định), luồng API chờ ngắn vì form có thể không hiện
    (lúc đó API gửi luôn mà không cần form).
    """
    if not _wait_for_profile_form(page, timeout_ms):
        raise RuntimeError(
            "Không thấy form hồ sơ (cả hai biến thể tên/ngày sinh)."
        )
    first_name = page.get_by_placeholder("First name", exact=True)
    last_name = page.get_by_placeholder("Last name", exact=True)
    try:
        first_name.wait_for(state="visible", timeout=5000)
        last_name.wait_for(state="visible", timeout=5000)
    except Exception:
        # Một số khu vực (ví dụ IP Mỹ) form không hỏi tên — bỏ qua
        # phần tên, chỉ điền ngày sinh.
        _status("Form không yêu cầu tên — bỏ qua, chỉ điền ngày sinh.")
    else:
        first_name.fill("Long")
        last_name.fill("long")
        _wait_for_input_value(page, first_name, "Long", "tên")
        _wait_for_input_value(page, last_name, "long", "họ")
        _status("Đã điền tên.")
    birth_date = _random_birth_date()
    _select_birth_date(page, birth_date)
    _status(
        "Đã chọn ngày sinh ngẫu nhiên: "
        f"{birth_date.day:02d}/{birth_date.month:02d}/{birth_date.year} "
        "(tuổi trên 18)."
    )
    return birth_date


def _wait_for_input_value(page, field, expected, label):
    deadline = time.monotonic() + 10
    while field.input_value() != expected:
        if time.monotonic() >= deadline:
            raise RuntimeError(f"Không xác nhận được {label} trong form Muse.ai.")
        page.wait_for_timeout(250)


def _select_birth_date(page, birth_date):
    month_names = (
        "January",
        "February",
        "March",
        "April",
        "May",
        "June",
        "July",
        "August",
        "September",
        "October",
        "November",
        "December",
    )
    targets = (
        ("Month", month_names[birth_date.month - 1], str(birth_date.month)),
        ("Day", str(birth_date.day), str(birth_date.day)),
        ("Year", str(birth_date.year), str(birth_date.year)),
    )
    for label, value, option_value in targets:
        native_select = page.locator(
            f'select[autocomplete="bday-{label.lower()}"]'
        )
        # Tên combobox: Muse.ai đặt đúng "Month"/"Day"/"Year",
        # còn Meta đặt "Select month"/"Select day"/"Select year"
        # (quan sát DOM 2026-11-13) — chấp nhận cả hai.
        control = page.get_by_role(
            "combobox", name=re.compile(f"^(Select )?{label}$", re.I)
        )
        if control.count():
            control = control.first
            control.wait_for(state="visible", timeout=BUTTON_TIMEOUT_MS)
            tag_name = control.evaluate("(element) => element.tagName.toLowerCase()")
            if tag_name == "select":
                control.select_option(value=option_value, timeout=BUTTON_TIMEOUT_MS)
                _wait_for_birthday_value(
                    page, control, option_value, value, label
                )
                _status(f"Đã chọn {label} sinh: {value}.")
                continue
            _click_when_ready(page, control, label)
        else:
            control = page.get_by_role(
                "button", name=re.compile(label, re.I)
            ).first
            _click_when_ready(page, control, label)

        option = page.get_by_role("option", name=value, exact=True)
        try:
            from playwright.sync_api import TimeoutError as PlaywrightTimeoutError

            option.first.wait_for(state="visible", timeout=1000)
            option.first.click(timeout=BUTTON_TIMEOUT_MS)
        except PlaywrightTimeoutError:
            if not native_select.count():
                raise RuntimeError(
                    f"Không tìm thấy mục {value} trong dropdown {label.lower()}."
                )
            native_select.select_option(
                value=option_value, timeout=BUTTON_TIMEOUT_MS
            )
        _wait_for_birthday_value(page, control, option_value, value, label)
        _status(f"Đã chọn {label} sinh: {value}.")


def _wait_for_birthday_value(page, control, option_value, value, label):
    deadline = time.monotonic() + 10
    while True:
        if _birthday_value_matches(control, option_value, value, label):
            return
        if time.monotonic() >= deadline:
            raise RuntimeError(
                f"Không xác nhận được {value} cho {label.lower()} sinh."
            )
        page.wait_for_timeout(250)


def _birthday_value_matches(control, option_value, value, label=None):
    tag_name = control.evaluate("(element) => element.tagName.toLowerCase()")
    if tag_name == "select":
        selected_value = control.input_value()
        displayed_value = control.locator("option:checked").inner_text().strip()
    else:
        selected_text = control.locator('[data-slot="select-value"]')
        displayed_value = (
            selected_text.inner_text().strip()
            if selected_text.count()
            else control.inner_text().strip()
        )
        selected_value = control.get_attribute("value")
    if selected_value is not None and selected_value != option_value:
        return False
    if displayed_value == value:
        return True
    # Combobox tự vẽ (Meta): inner_text gồm cả nhãn ("Month")
    # lẫn giá trị ("November") — "Month\nNovember" hoặc dính
    # liền "MonthNovember". Bỏ phần nhãn ở đầu rồi so, hoặc
    # giá trị là một dòng riêng trong đó. Không dùng endswith:
    # ngày "2" mà hiển thị "12" thì endswith vẫn khớp sai.
    if label and displayed_value.startswith(label):
        if displayed_value[len(label):].strip() == value:
            return True
    return value in [
        line.strip() for line in displayed_value.splitlines()
    ]


def _wait_for_browser_close(page):
    if page and not page.is_closed():
        page.wait_for_event("close")


def _click_card_submit(page):
    """Bấm nút gửi form thẻ sau khi điền xong.

    Hộp "Confirm you're a real person" chỉ bấm Submit payment.
    Form Muse thì Confirm, rồi Continue / Add card / Save / Next.
    Không bấm Learn more.
    """
    try:
        text = _plain(page.locator("body").inner_text(timeout=1500))
    except Exception:
        text = ""
    if "confirm you're a real person" in text or "submit payment" in text:
        names = ("Submit payment",)
    else:
        names = (
            "Submit payment",
            "Confirm",
            "Continue",
            "Add card",
            "Save",
            "Next",
        )
    deadline = time.monotonic() + 8
    while time.monotonic() < deadline:
        for name in names:
            try:
                button = page.get_by_role("button", name=name, exact=True)
            except Exception:
                continue
            target = _first_visible(button)
            if target is None:
                continue
            try:
                if not target.is_enabled():
                    continue
            except Exception:
                continue
            try:
                target.click(timeout=5000)
            except Exception:
                continue
            _status(f"Đã điền thẻ — bấm {name} để đi tiếp.")
            return True
        try:
            page.wait_for_timeout(300)
        except Exception:
            break
    return False


def _click_when_ready(page, locator, label):
    locator.wait_for(state="visible", timeout=BUTTON_TIMEOUT_MS)
    deadline = time.monotonic() + BUTTON_TIMEOUT_MS / 1000
    while not locator.is_enabled():
        if time.monotonic() >= deadline:
            raise RuntimeError(
                f"Nút {label} vẫn chưa bật sau "
                f"{BUTTON_TIMEOUT_MS // 1000} giây."
            )
        page.wait_for_timeout(250)
    page.wait_for_timeout(UI_SETTLE_MS)
    locator.click(timeout=BUTTON_TIMEOUT_MS)


def _mailbox_file_matches(email):
    """File mailbox{LANE_SUFFIX}.txt có đúng email cần chạy không.

    App chính luôn ghi file này trước khi mở helper (cả đăng ký,
    đăng ký Meta và đăng nhập Muse). File thiếu/hỏng/lệch email
    nghĩa là helper sắp đọc mã OTP từ hộp thư của tài khoản khác
    — phải dừng lại thay vì đăng nhập nhầm."""
    try:
        raw = paths.data_file(
            f"mailbox{LANE_SUFFIX}.txt"
        ).read_text(encoding="utf-8")
        data = json.loads(raw)
    except (OSError, ValueError):
        return False
    return (
        isinstance(data, dict)
        and data.get("email") == email
        and bool(data.get("provider"))
    )


def _load_mailbox(email):
    """Hộp thư của tài khoản này (app chính ghi mailbox.txt).

    App chính ghi {"provider", "email", "secret"} vào
    mailbox{LANE_SUFFIX}.txt trước khi mở helper — helper đọc
    thư đúng ở dịch vụ đó. Chạy helper độc lập (không có file,
    file hỏng, hoặc địa chỉ trong file khác email được giao)
    thì quay về tempmail.plus theo email như hành vi cũ.
    """
    try:
        raw = paths.data_file(
            f"mailbox{LANE_SUFFIX}.txt"
        ).read_text(encoding="utf-8")
        data = json.loads(raw)
    except (OSError, ValueError):
        data = None
    if (
        isinstance(data, dict)
        and data.get("email") == email
        and data.get("provider")
    ):
        loaded = dict(data)
        loaded["provider"] = data["provider"]
        loaded["email"] = email
        loaded["secret"] = data.get("secret") or ""
        return loaded
    return {
        "provider": mail_providers.DEFAULT_PROVIDER,
        "email": email,
        "secret": "",
    }


def _message_id(message):
    return message.get("id")


def _get_message_ids(mailbox):
    return {
        message_id
        for message_id in (
            _message_id(message)
            for message in mail_providers.list_messages(mailbox)
        )
        if message_id
    }


def _extract_strict_code(text):
    """Mã xác minh 6 số trong một đoạn văn bản.

    Ưu tiên 6 số liền nhau, rồi 3+3 cách nhau bằng khoảng
    trắng/gạch ngang ("482 891"). Trả về None khi không có.
    """
    found = re.findall(r"(?<!\d)\d{6}(?!\d)", text)
    if found:
        return found[0]
    spaced = re.search(r"(?<!\d)(\d{3})[ \u00a0\-](\d{3})(?!\d)", text)
    if spaced:
        return spaced.group(1) + spaced.group(2)
    return None


def _extract_loose_code(text):
    """Số 4-8 chữ số đầu tiên trong văn bản (fallback khi không
    có mã 6 số — tương thích mã 4/8 số nếu dịch vụ nào dùng)."""
    found = re.findall(r"(?<!\d)\d{4,8}(?!\d)", text)
    return found[0] if found else None


_EXISTING_LOGIN_PATTERNS = (
    r"\buse\s+code\s+\d{4,8}\s+to\s+log\s*in\b",
    r"\bto\s+log\s*in\b",
    r"\blog\s+into\s+your\s+meta\s+account\b",
    r"\blogin\s+code\b",
    r"để\s+đăng\s+nhập",
    r"đăng\s+nhập\s+vào\s+tài\s+khoản\s+meta",
    r"mã\s+đăng\s+nhập",
)

_NEW_ACCOUNT_PATTERNS = (
    r"confirm\s+your\s+email\s+for\s+your\s+new\s+meta\s+account",
    r"for\s+your\s+new\s+meta\s+account",
    r"\bnew\s+meta\s+account\b",
    r"\bconfirmation\s+code\b",
    r"xác\s+nhận\s+email\s+cho\s+tài\s+khoản\s+meta\s+mới",
    r"tài\s+khoản\s+meta\s+mới",
)


def _classify_meta_otp_email(subject, body):
    """Classify a Meta OTP email as 'new_account', 'existing_login', or 'other'.

    - 'existing_login': e.g. 'Use code 652543 to log in' /
      'You can log into your Meta Account... Login code ...'
    - 'new_account': e.g. 'Confirm your email for your new Meta account' /
      'Please confirm your email for your new Meta account... Confirmation code ...'
    - 'other': unrelated emails (e.g. card payment alerts) ignored in new-only mode.
    """
    combined = f"{subject or ''}\n{body or ''}".lower()
    if any(re.search(pat, combined) for pat in _EXISTING_LOGIN_PATTERNS):
        return "existing_login"
    if any(re.search(pat, combined) for pat in _NEW_ACCOUNT_PATTERNS):
        return "new_account"
    return "other"


def _verification_code_from_new_messages(mailbox, existing_ids,
                                         new_account_only=False):
    """Tìm mã xác minh trong các thư MỚI của hộp thư.

    Ưu tiên mã 6 số trên TOÀN BỘ thư mới trước (tiêu đề tất cả
    thư, rồi toàn văn tất cả thư), vì thư của Meta chứa số 4
    chữ số khác đứng trước mã thật — lấy số đầu tiên 4-8 chữ
    số sẽ vớ nhầm (live 2026-11-13: lấy "4828" thay vì mã 6
    số, form báo "should have 6 digits"). Chỉ khi không có mã
    6 số nào mới lấy số 4-8 chữ số đầu tiên.

    When new_account_only=True, only 'new_account' confirmation emails are
    accepted; an 'existing_login' email immediately raises _ExistingAccountError,
    and unrelated ('other') emails are ignored.
    """
    new_messages = []
    existing_login_subject = None
    for message in mail_providers.list_messages(mailbox):
        message_id = _message_id(message)
        if not message_id or message_id in existing_ids:
            continue
        subject = message.get("subject") or ""
        try:
            body = mail_providers.read_message(mailbox, message_id)
        except Exception:
            body = ""
        body = body or ""
        if new_account_only:
            kind = _classify_meta_otp_email(subject, body)
            if kind == "existing_login":
                if existing_login_subject is None:
                    existing_login_subject = subject or "Use code to log in"
                continue
            if kind != "new_account":
                continue
        new_messages.append((subject, body))
    for subject, _body in new_messages:
        code = _extract_strict_code(subject)
        if code:
            return code
    for _subject, body in new_messages:
        code = _extract_strict_code(body)
        if code:
            return code
    for subject, body in new_messages:
        code = _extract_loose_code(subject)
        if code:
            return code
        code = _extract_loose_code(body)
        if code:
            return code
    if new_account_only and existing_login_subject is not None:
        detail = (
            "EXISTING_ACCOUNT: Email đã có tài khoản Meta "
            f"(nhận thư đăng nhập '{existing_login_subject}', "
            "không phải thư tạo mới) — bỏ qua, không lưu."
        )
        _status(detail)
        raise _ExistingAccountError(detail)
    return None


def _verification_input(page):
    code_field = page.get_by_role(
        "textbox", name="6-digit security code"
    )
    if code_field.count():
        return code_field

    selectors = (
        'input[autocomplete="one-time-code"]',
        'input[name*="code" i]',
        'input[name*="otp" i]',
        'input[aria-label*="code" i]',
        'input[aria-label*="verification" i]',
        'input[placeholder*="code" i]',
        'input[placeholder*="verification" i]',
        'input[inputmode="numeric"]',
    )
    for selector in selectors:
        fields = page.locator(f"{selector}:visible")
        if fields.count():
            return fields
    return None


def _wait_for_verification_code(page, mailbox, existing_ids,
                                 reject_blocked=False,
                                 new_account_only=False):
    timeout_seconds = (
        GMAIL_CODE_TIMEOUT_SECONDS if new_account_only else CODE_TIMEOUT_SECONDS
    )
    deadline = time.monotonic() + timeout_seconds
    code = None
    warned = False
    while time.monotonic() < deadline:
        if page.is_closed():
            raise RuntimeError("Cửa sổ Chromium đã đóng trước khi xác minh.")
        _raise_if_muse_waitlist(page)
        if reject_blocked == "browser":
            # Đăng nhập lại lấy cookie: đóng trình duyệt này,
            # người gọi mở trình duyệt mới. Không chờ hết giờ OTP.
            _reject_blocked_request_browser(page)
        elif _muse_request_blocked(page) == "attempts" or reject_blocked:
            # 'Too many attempts' trên form email thì bỏ proxy ở
            # cả đăng ký lẫn đăng nhập Muse. 'Couldn't complete'
            # vẫn chỉ bỏ proxy khi đang đăng nhập Muse.
            _reject_blocked_request_proxy(page)
        if code is None:
            try:
                code = _verification_code_from_new_messages(
                    mailbox, existing_ids, new_account_only=new_account_only
                )
            except _ExistingAccountError:
                raise
            except Exception:
                # Một lần rớt kết nối tới dịch vụ mail không
                # được giết cả tài khoản — bỏ qua lượt kiểm tra
                # này và thử lại ở vòng chờ tiếp theo.
                if not warned:
                    _status(
                        "Kiểm tra hộp thư bị rớt kết nối — đang thử lại..."
                    )
                    warned = True
        fields = _verification_input(page)
        if code and fields:
            return code
        page.wait_for_timeout(4000)
    if new_account_only:
        detail = (
            "OTP_TIMEOUT: Chờ quá 2 phút (120 giây) không thấy mã xác minh "
            "về mail tổng — bỏ tài khoản này."
        )
        _status(detail)
        raise TimeoutError(detail)
    raise TimeoutError(
        f"Không tìm thấy mã xác minh mới trong hộp thư "
        f"{mailbox['provider']} sau {timeout_seconds} giây."
    )


def _fill_verification_code(page, code):
    fields = _verification_input(page)
    if not fields:
        raise RuntimeError("Không tìm thấy ô nhập mã xác minh trên Muse.ai.")
    if fields.count() == 1:
        fields.first.fill(code)
        return
    if fields.count() == len(code):
        for index, digit in enumerate(code):
            fields.nth(index).fill(digit)
        return
    raise RuntimeError(
        "Form mã xác minh của Muse.ai không khớp với định dạng mã nhận được."
    )


def _submit_meta_login_code(page):
    """Bấm nút "Log in" trên màn OTP của Meta sau khi đã điền mã.

    Đăng nhập Muse bằng tài khoản Meta có thể qua màn "Check
    your email" của auth.meta.com thay vì form của Muse.ai — màn
    đó KHÔNG tự gửi, phải bấm "Log in" sau khi điền mã (gặp live
    2026-11-13 16:10). Chỉ bấm khi ô mã vẫn còn (form chưa tự
    gửi) và nút "Log in" hiện + bấm được — form của Muse.ai tự
    gửi nên không có nút đó, gọi hàm này ở đó là không làm gì.
    """
    fields = _verification_input(page)
    if not fields:
        return
    try:
        button = page.get_by_role("button", name="Log in", exact=True)
    except Exception:
        return
    if button.count() == 0:
        return
    # Nút chỉ bật sau khi mã đã vào ô (React cập nhật trạng thái)
    # — đợi tối đa ~5 giây.
    for _ in range(10):
        try:
            if button.first.is_visible() and button.first.is_enabled():
                button.first.click(timeout=5000)
                _status("Đã bấm Log in sau khi điền mã.")
                return
        except Exception:
            return
        page.wait_for_timeout(500)


def _show_error(title, detail):
    """Hộp thoại lỗi khi chạy tay trên máy có giao diện.

    Lượt web chạy ẩn trên máy chủ không cài tkinter: in lỗi ra
    thay vì sập ngay lúc mở file.
    """
    try:
        import tkinter as tk
        from tkinter import messagebox
    except ImportError:
        print(f"{title}: {detail}", file=sys.stderr)
        return
    root = tk.Tk()
    root.withdraw()
    messagebox.showerror(title, detail, parent=root)
    root.destroy()


if __name__ == "__main__":
    main()
