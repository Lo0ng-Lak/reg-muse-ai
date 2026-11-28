"""Kiểm tra cookie Muse còn hoạt động hay đã die.

Không chỉ "có cookie là được": một cookie có thể còn trong
hạn 7 ngày nhưng đã chết (đăng xuất ở nơi khác, phiên bị thu
hồi...). Kiểm tra thật qua BrowserChecker: trình duyệt Chromium
headless (không mở cửa sổ), gắn cookie vào rồi mở trang chủ
Muse và đọc dấu hiệu trên trang:

- Sống: đang ở muse.ai, có ô chat, và không còn màn đăng nhập.
- Die: bị đẩy về trang đăng nhập, hoặc trang vẫn hiện Log in.
  Ô chat một mình không đủ — trang chưa đăng nhập cũng có.
- Không rõ: trang không nhận diện được, hoặc mạng lỗi — không
  đoán mò sống/chết khi không chắc.

Kiểm tra bằng urllib (check_cookie) KHÔNG dùng được nữa:
meta.ai trả 403 "Client challenge" cho client không phải trình
duyệt — hàm đó giữ lại cho test/tham chiếu. Kết quả được cache
theo email trong cookie_health.json (cạnh accounts.xlsx) để
dashboard không phải gọi lại mỗi lần mở.
"""

import json
import threading
import time
import urllib.error
import urllib.request
from datetime import datetime

import paths


# Khoá ghi cache kiểm tra: job kiểm tra chạy nhiều luồng, mỗi
# luồng đọc-sửa-ghi cookie_health.json — không khoá thì hai
# luồng đọc cùng một bản rồi ghi đè lên nhau, mất kết quả.
_CACHE_LOCK = threading.Lock()


MUSE_HOME_URL = "https://muse.ai/"
# hatch_sess là cookie của muse.ai. Gắn thêm www.meta.ai vì
# trang có thể chuyển qua lại giữa hai miền.
COOKIE_URLS = (
    "https://muse.ai/",
    "https://www.meta.ai/",
)
CHECK_TIMEOUT_SECONDS = 10
HEALTH_CACHE_FILE = "cookie_health.json"

# Dấu hiệu giao diện chat đã đăng nhập (ô chat của Muse — cùng
# dấu hiệu helper dùng để nhận diện giao diện, xem
# browser_helper._is_muse_chat_ui).
ALIVE_MARKERS = ("Ask Meta AI",)
DEAD_MARKERS = ("muse is disconnected", "we disconnected muse")

STATUS_ALIVE = "song"
STATUS_DEAD = "chet"
STATUS_UNKNOWN = "khong-ro"
STATUS_HOPELESS = "het-cuu"

STATUS_LABELS = {
    STATUS_ALIVE: "Hoạt động",
    STATUS_DEAD: "Die",
    STATUS_UNKNOWN: "Chưa xác minh",
    STATUS_HOPELESS: "Hết cứu",
}

_BROWSER_UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/120.0.0.0 Safari/537.36"
)

# Không cần ảnh, font, video để biết cookie sống hay chết —
# chỉ cần chữ trên trang. Tắt những thứ này thì trang nhẹ hơn
# và hết chờ sớm hơn.
_HEAVY_RESOURCE_TYPES = ("image", "media", "font")
_BROWSER_LAUNCH_ARGS = (
    "--disable-gpu",
    "--disable-extensions",
    "--disable-background-networking",
    "--mute-audio",
    "--blink-settings=imagesEnabled=false",
)


def _default_fetch(url, cookie, timeout):
    """GET trang Muse kèm cookie -> (url cuối, body text).

    urllib tự theo redirect; url cuối cho biết có bị đẩy về
    màn đăng nhập không.
    """
    request = urllib.request.Request(
        url,
        headers={"Cookie": cookie, "User-Agent": _BROWSER_UA},
    )
    with urllib.request.urlopen(request, timeout=timeout) as response:
        body = response.read().decode("utf-8", errors="replace")
        return response.geturl(), body


def _ket_luan_dang_nhap(url, body):
    """Đọc URL + HTML sau khi gắn cookie.

    Còn sống chỉ khi đang ở muse.ai, có ô chat, và không còn
    chữ đăng nhập. Trả None khi chưa đủ dấu hiệu.
    """
    lowered_url = (url or "").lower()
    lowered_body = (body or "").lower()
    if any(marker in lowered_body for marker in DEAD_MARKERS):
        return (
            STATUS_DEAD,
            "tài khoản bị ngắt kết nối (Muse is disconnected)",
        )
    if (
        "login" in lowered_url
        or "auth.meta.com" in lowered_url
        or "log in or create an account" in lowered_body
        or "sign in to continue" in lowered_body
    ):
        return STATUS_DEAD, "bị đẩy về màn đăng nhập"
    in_app = "muse.ai" in lowered_url and not any(
        part in lowered_url
        for part in (
            "/access",
            "signup",
            "sign-up",
            "checkpoint",
            "verification",
            "onboarding",
            "welcome",
        )
    )
    has_chat = any(
        marker.lower() in lowered_body for marker in ALIVE_MARKERS
    )
    has_login = "log in" in lowered_body or "sign in" in lowered_body
    if in_app and has_chat and not has_login:
        return STATUS_ALIVE, "đã đăng nhập vào giao diện Muse"
    if has_login:
        return STATUS_DEAD, "trang hiện màn đăng nhập"
    return None


def check_cookie(cookie, fetcher=None, url=MUSE_HOME_URL):
    """Kiểm tra một cookie -> (status, detail).

    fetcher(url, cookie, timeout) -> (final_url, body) — dùng
    mặc định (urllib) khi không đưa vào; test đưa fetcher giả
    để không cần mạng thật. Không có hatch_sess thì cookie
    chưa bao giờ là phiên đăng nhập dùng được (cùng tiêu chuẩn
    _relogin_done_emails dùng để tính mail đã lấy cookie).
    """
    text = (cookie or "").strip()
    if not text:
        return STATUS_DEAD, "không có cookie"
    if "hatch_sess=" not in text:
        return STATUS_DEAD, "không có hatch_sess"
    fetch = fetcher or _default_fetch
    try:
        final_url, body = fetch(url, text, CHECK_TIMEOUT_SECONDS)
    except (urllib.error.URLError, OSError, TimeoutError) as error:
        return STATUS_UNKNOWN, f"không gọi được Muse ({error})"
    except Exception as error:
        return STATUS_UNKNOWN, f"không kiểm tra được ({error})"
    verdict = _ket_luan_dang_nhap(final_url, body)
    if verdict is not None:
        return verdict
    return STATUS_UNKNOWN, "trang trả về không nhận diện được"


def _health_cache_path():
    return paths.APP_DATA / HEALTH_CACHE_FILE


def load_health_cache():
    """Cache kiểm tra: {email_lower: {status, checked_at, detail}}."""
    try:
        data = json.loads(
            _health_cache_path().read_text(encoding="utf-8")
        )
    except (OSError, ValueError):
        return {}
    return data if isinstance(data, dict) else {}


def save_health_cache(cache):
    try:
        path = _health_cache_path()
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(
            json.dumps(cache, ensure_ascii=False), encoding="utf-8"
        )
    except OSError:
        pass


def check_and_cache(email, cookie, fetcher=None, checker=None,
                    fast_checker=None):
    """Kiểm tra cookie của một email rồi lưu kết quả vào cache.

    Trả về dict {status, checked_at, detail}. Có `checker`
    (trình duyệt) thì luôn dùng trình duyệt: gắn cookie, mở
    muse.ai, chỉ ghi Còn sống khi đã vào giao diện và không
    còn màn đăng nhập. Không có trình duyệt thì dùng yêu cầu
    nhanh, và yêu cầu nhanh không được kết luận Còn sống.
    """
    if checker is not None:
        status, detail = checker.check(cookie)
        nguon = "trinh-duyet"
    elif fast_checker is not None:
        status, detail = fast_checker.check(cookie)
        nguon = ""
        if status == STATUS_ALIVE:
            status, detail = (
                STATUS_UNKNOWN,
                "yêu cầu nhanh không chứng minh được đăng nhập",
            )
    else:
        status, detail = check_cookie(cookie, fetcher=fetcher)
        nguon = ""
    entry = {
        "status": status,
        "checked_at": datetime.now().astimezone().isoformat(
            timespec="seconds"
        ),
        "detail": detail,
        "nguon": nguon,
    }
    with _CACHE_LOCK:
        cache = load_health_cache()
        cache[(email or "").strip().lower()] = entry
        save_health_cache(cache)
    return entry


def ghi_con_song(email, detail="đăng nhập lại xong, đã vào được chat"):
    """Ghi tài khoản là còn sống sau khi đăng nhập lại lấy được cookie.

    Đăng nhập lại đã vào chat và có hatch_sess. Cache kiểm tra
    vẫn đang giữ Die của cookie cũ thì số Còn sống không tăng
    và số Die không giảm. Ghi đè kết quả đó.
    """
    key = (email or "").strip().lower()
    if not key:
        return None
    entry = {
        "status": STATUS_ALIVE,
        "checked_at": datetime.now().astimezone().isoformat(
            timespec="seconds"
        ),
        "detail": detail,
    }
    with _CACHE_LOCK:
        cache = load_health_cache()
        cache[key] = entry
        save_health_cache(cache)
    return entry


def ghi_het_cuu(email, detail):
    """Ghi tài khoản là hết cứu: đăng nhập lại không lấy lại được.

    Die còn có thể đăng nhập lại. Hết cứu thì không đưa vào
    lượt đăng nhập lại nữa. detail là lý do cụ thể.
    """
    key = (email or "").strip().lower()
    if not key:
        return None
    entry = {
        "status": STATUS_HOPELESS,
        "checked_at": datetime.now().astimezone().isoformat(
            timespec="seconds"
        ),
        "detail": detail or "hết cứu",
    }
    with _CACHE_LOCK:
        cache = load_health_cache()
        cache[key] = entry
        save_health_cache(cache)
    return entry


def nang_dang_nhap_meta_thanh_song(rows, da_vao):
    """Mail đã vào Muse từ Meta mà cookie này chưa được kiểm tra.

    Vào được chat là còn sống tại lúc lấy cookie. Chưa có kết quả
    kiểm tra sau mốc đó thì ghi Còn sống, để vòng kiểm tra không
    mở trình duyệt cho đúng tài khoản vừa đăng nhập. Đã kiểm tra
    sau lúc lấy cookie thì giữ kết quả đó.
    da_vao: email (chữ thường) -> thời điểm đăng nhập.
    """
    if not da_vao:
        return False
    by_email = {
        (row.get("email") or "").strip().lower(): row for row in rows
    }
    changed = False
    with _CACHE_LOCK:
        cache = load_health_cache()
        for email, when_login in da_vao.items():
            row = by_email.get((email or "").strip().lower())
            if not row:
                continue
            cookie = row.get("cookie") or ""
            taken = row.get("cookie_taken_at") or when_login or ""
            if "hatch_sess=" not in cookie or not taken:
                continue
            current = cache.get(email) or {}
            checked = current.get("checked_at") or ""
            if checked and checked >= taken:
                continue
            cache[(email or "").strip().lower()] = {
                "status": STATUS_ALIVE,
                "checked_at": taken,
                "detail": "đăng nhập Muse từ Meta xong, đã vào được chat",
            }
            changed = True
        if changed:
            save_health_cache(cache)
    return changed


def nang_cookie_moi_thanh_song(rows):
    """Cookie lấy sau lần kiểm tra gần nhất thì tính là còn sống.

    Dùng cho các lượt đăng nhập lại đã ghi cookie mới trước khi
    có bước ghi Còn sống. Chỉ nâng khi đã từng kiểm tra và mốc
    lấy cookie đứng sau mốc kiểm tra.
    """
    changed = False
    with _CACHE_LOCK:
        cache = load_health_cache()
        for row in rows:
            email = (row.get("email") or "").strip().lower()
            cookie = row.get("cookie") or ""
            taken = row.get("cookie_taken_at") or ""
            if (
                not email
                or "hatch_sess=" not in cookie
                or not taken
            ):
                continue
            current = cache.get(email) or {}
            checked = current.get("checked_at") or ""
            if not checked or taken <= checked:
                continue
            if current.get("status") == STATUS_ALIVE:
                continue
            cache[email] = {
                "status": STATUS_ALIVE,
                "checked_at": taken,
                "detail": "cookie mới sau đăng nhập lại",
            }
            changed = True
        if changed:
            save_health_cache(cache)
    return changed


BROWSER_CHECK_TIMEOUT_MS = 20000


def _is_valid_cookie_name(name):
    """Tên cookie hợp lệ theo RFC 7230 (token)."""
    if not name:
        return False
    return all(
        33 <= ord(ch) <= 126 and ch not in "()<>@,;:\\\"/[]?={} \t"
        for ch in name
    )


def _is_valid_cookie_value(value):
    """Giá trị cookie hợp lệ: ASCII in được, trừ dấu cách,
    dấu phẩy, chấm phẩy, nháy kép, gạch chéo ngược (Chromium
    từ chối cả lệnh gắn cookie khi một giá trị chứa các ký tự
    này — lỗi 'Invalid cookie fields' 2026-11-17)."""
    return all(
        33 <= ord(ch) <= 126 and ch not in '",;\\' for ch in value
    )


def _is_challenge_page(body):
    """Trang chặn bot (Cloudflare và tương tự): chưa phải giao
    diện thật, chờ thêm cũng chỉ thấy màn này."""
    return any(
        marker in (body or "").lower()
        for marker in (
            "checking your browser",
            "verify you are human",
            "attention required",
            "just a moment",
            "cloudflare",
        )
    )


def _chan_tai_nguyen_nang(context):
    """Chặn ảnh, font, video trên context kiểm tra.

    Context giả trong test không có route() thì bỏ qua.
    """
    route = getattr(context, "route", None)
    if route is None:
        return

    def _handle(request_route):
        request = getattr(request_route, "request", None)
        kind = getattr(request, "resource_type", "")
        if kind in _HEAVY_RESOURCE_TYPES:
            request_route.abort()
        else:
            request_route.continue_()

    try:
        route("**/*", _handle)
    except Exception:
        pass


def _thay_o_chat(page):
    """True khi ô chat đã có trên trang.

    Hỏi đúng phần tử thay vì kéo cả HTML (page.content() nặng
    và chậm trên SPA). Trang giả không có get_by_placeholder
    thì trả None để người gọi đọc HTML như cũ.
    """
    probe = getattr(page, "get_by_placeholder", None)
    if probe is None:
        return None
    try:
        return probe("Ask Meta AI").count() > 0
    except Exception:
        return None


def _locator_dang_hien(locator):
    try:
        if locator.count() <= 0:
            return False
        first = getattr(locator, "first", locator)
        visible = getattr(first, "is_visible", None)
        if visible is None:
            return True
        return bool(visible())
    except Exception:
        return False


def _thay_man_dang_nhap(page):
    """True khi màn đăng nhập đang hiện trước mắt.

    Chỉ nhận tiêu đề hoặc nút đang nhìn thấy. Chữ "Log in" nằm
    trong mã trang của tài khoản đã vào Muse không tính — đó là
    lý do xuất báo Die trong khi kiểm tra lại thì vẫn còn sống.
    Không hỏi được phần tử thì trả None để đọc HTML.
    """
    text = getattr(page, "get_by_text", None)
    role = getattr(page, "get_by_role", None)
    if text is None and role is None:
        return None
    try:
        if text is not None:
            for heading in (
                "Log in or create an account",
                "Sign in to continue",
            ):
                try:
                    loc = text(heading, exact=True)
                except TypeError:
                    return None
                if _locator_dang_hien(loc):
                    return True
        if role is not None:
            for name in ("Log in", "Sign in"):
                try:
                    loc = role("button", name=name, exact=True)
                except TypeError:
                    break
                if _locator_dang_hien(loc):
                    return True
        return False
    except Exception:
        return None


def clean_cookie_pairs(pairs):
    """Lọc các cặp cookie trước khi gắn vào trình duyệt: bỏ tên
    rỗng, giá trị chứa ký tự cấm, trùng tên thì giữ cái sau.
    Cookie thật của Meta có thể kèm vài cookie phụ có giá trị
    lạ — bỏ chúng đi chứ không để cả lệnh gắn cookie sập theo.
    """
    cleaned = {}
    for name, value in pairs:
        if not _is_valid_cookie_name(name):
            continue
        if not _is_valid_cookie_value(value):
            continue
        cleaned[name] = value
    return list(cleaned.items())


def parse_cookie_string(text):
    """Chuỗi cookie 'a=1; b=2' -> [(tên, giá trị)]."""
    pairs = []
    for part in (text or "").split(";"):
        part = part.strip()
        if not part or "=" not in part:
            continue
        name, value = part.split("=", 1)
        name, value = name.strip(), value.strip()
        if name:
            pairs.append((name, value))
    return pairs


class BrowserChecker:
    """Kiểm tra cookie bằng trình duyệt thật, headless (không mở
    cửa sổ): một browser dùng chung cho cả lượt kiểm tra, mỗi
    cookie một context sạch rồi đóng.

    meta.ai chặn kiểm tra bằng urllib (403 "Client challenge" —
    đòi trình duyệt chạy JavaScript), nên kiểm tra sống/chết
    phải qua trình duyệt thật. Chậm hơn nhiều (vài giây một
    cookie) nhưng mới có kết quả thật.
    """

    def __init__(self, launcher=None, timeout_ms=None):
        # launcher: hàm () -> browser (để test đưa browser giả).
        # timeout_ms: tối đa chờ một cookie (mặc định 20 giây).
        self._launcher = launcher
        self._timeout_ms = (
            BROWSER_CHECK_TIMEOUT_MS
            if timeout_ms is None
            else timeout_ms
        )
        self._playwright = None
        self._browser = None

    def start(self):
        """Mở trình duyệt headless.

        Lỗi -> RuntimeError với hướng dẫn cài đặt (không để job
        chạy cả nghìn lần vô ích).
        """
        if self._launcher is not None:
            try:
                self._browser = self._launcher()
            except ImportError as error:
                raise RuntimeError(
                    "Thiếu Playwright — kiểm tra sống/chết cần "
                    "trình duyệt thật. Cài bằng lệnh:\n"
                    "`py -m pip install -r requirements.txt`\n"
                    "`py -m playwright install chromium`\n\n"
                    f"{error}"
                ) from error
            return
        try:
            from playwright.sync_api import sync_playwright
        except ImportError as error:
            raise RuntimeError(
                "Thiếu Playwright — kiểm tra sống/chết cần trình "
                "duyệt thật. Cài bằng lệnh:\n"
                "`py -m pip install -r requirements.txt`\n"
                "`py -m playwright install chromium`\n\n"
                f"{error}"
            ) from error
        try:
            self._playwright = sync_playwright().start()
            self._browser = self._playwright.chromium.launch(
                headless=True,
                args=list(_BROWSER_LAUNCH_ARGS),
            )
        except Exception as error:
            self.close()
            raise RuntimeError(
                "Không mở được trình duyệt kiểm tra: "
                f"{error}"
            ) from error

    def smoke_test(self):
        """Mở thử một trang trắng: trình duyệt mở được nhưng
        không tạo được trang thì cũng không kiểm tra được gì —
        để job dừng ngay với lý do thật thay vì chết lặng."""
        context = self._browser.new_context()
        try:
            page = context.new_page()
            try:
                page.goto("about:blank", timeout=10000)
            finally:
                page.close()
        finally:
            context.close()

    def check(self, cookie):
        """Kiểm tra một cookie -> (status, detail).

        Gắn cookie bằng `url` (dạng Playwright khuyên dùng) sau
        khi lọc bỏ cặp lỗi/trùng — một cookie phụ có giá trị lạ
        không được làm sập cả lần kiểm tra (lỗi 2026-11-17:
        add_cookies ném 'Invalid cookie fields' và giết chết
        cả 5 luồng kiểm tra). Gắn cookie lỗi -> chưa rõ, không
        ném ra ngoài.
        """
        text = (cookie or "").strip()
        if not text or "hatch_sess=" not in text:
            return STATUS_DEAD, "không có hatch_sess"
        pairs = clean_cookie_pairs(parse_cookie_string(text))
        if not any(name == "hatch_sess" for name, _ in pairs):
            return STATUS_DEAD, "không có hatch_sess"
        context = self._browser.new_context()
        _chan_tai_nguyen_nang(context)
        try:
            try:
                context.add_cookies(
                    [
                        {
                            "name": name,
                            "value": value,
                            "url": cookie_url,
                        }
                        for cookie_url in COOKIE_URLS
                        for name, value in pairs
                    ]
                )
            except Exception as error:
                return (
                    STATUS_UNKNOWN,
                    f"không gắn được cookie ({error})",
                )
            page = context.new_page()
            try:
                try:
                    # domcontentloaded thay vì load: chỉ cần HTML
                    # về là vòng chờ ổn định bên dưới lo phần còn
                    # lại — không chờ hình/font phụ tải xong
                    # (mỗi cookie nhanh hơn).
                    page.goto(
                        MUSE_HOME_URL,
                        timeout=self._timeout_ms,
                        wait_until="domcontentloaded",
                    )
                except Exception as error:
                    return (
                        STATUS_UNKNOWN,
                        f"không mở được muse.ai ({error})",
                    )
                # Chờ trang ổn định rồi mới đọc: meta.ai là SPA,
                # load xong vẫn còn điều hướng/challenge/render —
                # đọc ngay thì gặp 'page is navigating' hoặc
                # trang rỗng/chưa nhận diện được (lỗi 2026-11-17).
                deadline = (
                    time.monotonic() + self._timeout_ms / 1000
                )
                while True:
                    url = (page.url or "").lower()
                    # Màn đăng nhập đang hiện thì mới là Die.
                    # Chữ "Log in" trong mã trang, hoặc URL vừa
                    # lướt qua chữ login lúc chuyển trang, không
                    # được kết luận chết.
                    dang_nhap = _thay_man_dang_nhap(page)
                    chat = _thay_o_chat(page)
                    in_app = "muse.ai" in url and not any(
                        part in url
                        for part in (
                            "/access",
                            "signup",
                            "sign-up",
                            "checkpoint",
                            "verification",
                            "onboarding",
                            "welcome",
                        )
                    )
                    if chat is True and dang_nhap is False and in_app:
                        return (
                            STATUS_ALIVE,
                            "đã đăng nhập vào giao diện Muse",
                        )
                    if dang_nhap is True:
                        return STATUS_DEAD, "trang hiện màn đăng nhập"
                    het_gio = time.monotonic() >= deadline
                    on_login = (
                        "login" in url or "auth.meta.com" in url
                    )
                    if het_gio and on_login:
                        return STATUS_DEAD, "bị đẩy về màn đăng nhập"
                    # Playwright thật: chưa thấy dấu hiệu thì chưa
                    # kéo cả HTML. Chỉ đọc HTML khi không hỏi
                    # được phần tử (trang giả) hoặc đã hết giờ
                    # (để nhận trang challenge).
                    probed = chat is not None or dang_nhap is not None
                    if probed and not het_gio:
                        page.wait_for_timeout(250)
                        continue
                    try:
                        body = (page.content() or "").lower()
                    except Exception:
                        # Trang đang điều hướng: chưa đọc được,
                        # chờ tiếp thay vì kết luận.
                        body = ""
                    if not probed:
                        verdict = _ket_luan_dang_nhap(url, body)
                        if verdict is not None:
                            return verdict
                    if time.monotonic() >= deadline:
                        if _is_challenge_page(body):
                            return (
                                STATUS_UNKNOWN,
                                "trang đang kiểm tra bot "
                                "(challenge)",
                            )
                        if not body.strip():
                            return (
                                STATUS_UNKNOWN,
                                "trang tải chưa xong nội dung",
                            )
                        return (
                            STATUS_UNKNOWN,
                            "trang trả về không nhận diện được",
                        )
                    page.wait_for_timeout(250)
            except Exception as error:
                return (
                    STATUS_UNKNOWN,
                    f"không kiểm tra được ({error})",
                )
            finally:
                page.close()
        finally:
            context.close()

    def close(self):
        if self._browser is not None:
            try:
                self._browser.close()
            except Exception:
                pass
            self._browser = None
        if self._playwright is not None:
            try:
                self._playwright.stop()
            except Exception:
                pass
            self._playwright = None


class ApiChecker:
    """Yêu cầu nhanh: một GET tới meta.ai bằng ngăn xếp mạng của
    Chromium (APIRequestContext) — cùng dấu vân tay TLS với trình
    duyệt thật nên không bị 403 \"Client challenge\" như urllib —
    rồi đọc dấu hiệu sống/chết ngay trong HTML/URL trả về.

    Nhanh hơn trình duyệt thật nhiều (một yêu cầu HTTP thay vì
    mở trang + chờ SPA render), nhưng chỉ kết luận khi dấu hiệu
    rõ ràng: giao diện chat trong HTML -> sống; bị đẩy về màn
    đăng nhập (URL hoặc HTML) -> chết. Còn lại trả chưa rõ và
    người gọi phải qua BrowserChecker — không bao giờ đoán mò.
    Chưa kiểm chứng được với meta.ai thật trên máy ảo này
    (meta.ai bị chặn, không có Playwright): lần chạy đầu trên
    máy Windows sẽ cho thấy tỉ lệ yêu cầu nhanh kết luận được
    bao nhiêu (xem chi tiết \"(yêu cầu nhanh)\" trong log job).
    """

    def __init__(self, launcher=None):
        # launcher: hàm () -> APIRequestContext (test đưa giả).
        self._launcher = launcher
        self._playwright = None
        self._request = None

    def start(self):
        """Mở ngăn xếp yêu cầu (không mở trình duyệt)."""
        if self._launcher is not None:
            try:
                self._request = self._launcher()
            except ImportError as error:
                raise RuntimeError(
                    "Thiếu Playwright — yêu cầu nhanh cần ngăn "
                    "xếp mạng của Chromium. Cài bằng lệnh:\n"
                    "`py -m pip install -r requirements.txt`\n"
                    "`py -m playwright install chromium`\n\n"
                    f"{error}"
                ) from error
            return
        try:
            from playwright.sync_api import sync_playwright
        except ImportError as error:
            raise RuntimeError(
                "Thiếu Playwright — yêu cầu nhanh cần ngăn xếp "
                "mạng của Chromium. Cài bằng lệnh:\n"
                "`py -m pip install -r requirements.txt`\n"
                "`py -m playwright install chromium`\n\n"
                f"{error}"
            ) from error
        try:
            self._playwright = sync_playwright().start()
            self._request = self._playwright.request.new_context()
        except Exception as error:
            self.close()
            raise RuntimeError(
                "Không mở được yêu cầu nhanh: " f"{error}"
            ) from error

    def check(self, cookie):
        """Một GET kèm cookie -> (status, detail).

        Sống/chết chỉ khi dấu hiệu rõ; không nhận diện được thì
        trả chưa rõ để người gọi qua trình duyệt thật.
        """
        text = (cookie or "").strip()
        if not text or "hatch_sess=" not in text:
            return STATUS_DEAD, "không có hatch_sess"
        try:
            response = self._request.get(
                MUSE_HOME_URL,
                headers={"Cookie": text, "User-Agent": _BROWSER_UA},
                timeout=CHECK_TIMEOUT_SECONDS * 1000,
            )
            final_url = (response.url or "").lower()
            body = (response.text() or "").lower()
        except Exception as error:
            return (
                STATUS_UNKNOWN,
                f"không gọi được (yêu cầu nhanh) ({error})",
            )
        verdict = _ket_luan_dang_nhap(final_url, body)
        if verdict is not None and verdict[0] == STATUS_DEAD:
            status, detail = verdict
            return status, detail + " (yêu cầu nhanh)"
        if any(
            marker.lower() in body for marker in ALIVE_MARKERS
        ):
            return (
                STATUS_UNKNOWN,
                "HTML có ô chat nhưng chưa chứng minh được "
                "đăng nhập (yêu cầu nhanh)",
            )
        return (
            STATUS_UNKNOWN,
            "không nhận diện được qua yêu cầu nhanh",
        )

    def close(self):
        if self._request is not None:
            try:
                self._request.dispose()
            except Exception:
                pass
            self._request = None
        if self._playwright is not None:
            try:
                self._playwright.stop()
            except Exception:
                pass
            self._playwright = None
