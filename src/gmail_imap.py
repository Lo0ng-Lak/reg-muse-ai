"""Master Gmail IMAP OTP provider for pre-provided Gmail registration mode.

Connects to a single master Gmail mailbox via IMAP4_SSL (App Password),
scans recent messages across INBOX (and Spam when available), and filters
strictly for messages targeting a specific sub-Gmail address via forwarding
headers (To, Cc, Delivered-To, X-Forwarded-For, X-Forwarded-To,
X-Original-To, Envelope-To, Resent-From, From, Reply-To, Received) as well
as decoded message body text.
"""

from email import message_from_bytes
from email.header import decode_header, make_header
from html.parser import HTMLParser
import html
import imaplib
import re
import socket
import ssl
import threading


PROVIDER_ID = "gmail_imap"
DEFAULT_IMAP_HOST = "imap.gmail.com"
DEFAULT_IMAP_PORT = 993
IMAP_TIMEOUT_SECONDS = 25
MAX_SCAN_MESSAGES = 35
MAX_BODY_FETCH_BYTES = 512 * 1024

_RECIPIENT_HEADERS = (
    "To",
    "Cc",
    "Delivered-To",
    "X-Forwarded-For",
    "X-Forwarded-To",
    "X-Original-To",
    "Original-Recipient",
    "Envelope-To",
    "Resent-From",
    "Resent-To",
    "From",
    "Reply-To",
    "Received",
)

_IGNORED_SENDERS = (
    "forwarding-noreply@google.com",
)

_SPAM_FOLDER_CANDIDATES = (
    "[Gmail]/Spam",
    '"[Gmail]/Spam"',
    "[Google Mail]/Spam",
    '"[Google Mail]/Spam"',
)

# Per-process cache keyed by (master_email_lower, folder_label, uid_str).
# Each entry holds {"subject", "headers_blob", "from_lower", "body", "body_loaded", "size"}.
_CACHE_LOCK = threading.Lock()
_MESSAGE_CACHE = {}


class _HtmlTextExtractor(HTMLParser):
    def __init__(self):
        super().__init__()
        self.parts = []

    def handle_data(self, data):
        value = data.strip()
        if value:
            self.parts.append(value)


def _html_to_text(value):
    parser = _HtmlTextExtractor()
    parser.feed(str(value or ""))
    return html.unescape("\n".join(parser.parts))


def _decode_mime_header(value):
    if not value:
        return ""
    try:
        return str(make_header(decode_header(str(value))))
    except Exception:
        return str(value)


def _decode_payload_bytes(payload, charset):
    if payload is None:
        return ""
    if isinstance(payload, str):
        return payload
    encodings = [charset] if charset else []
    encodings.extend(["utf-8", "latin-1"])
    for enc in encodings:
        try:
            return payload.decode(enc, errors="replace")
        except LookupError:
            continue
    return payload.decode("utf-8", errors="replace")


def _extract_body_text(msg):
    """Extract readable plain text from an email.message.Message."""
    plain_parts = []
    html_parts = []
    if msg.is_multipart():
        for part in msg.walk():
            disposition = (part.get("Content-Disposition") or "").lower()
            if "attachment" in disposition:
                continue
            ctype = (part.get_content_type() or "").lower()
            if ctype not in ("text/plain", "text/html"):
                continue
            payload = part.get_payload(decode=True)
            if payload is None:
                continue
            text = _decode_payload_bytes(payload, part.get_content_charset())
            if ctype == "text/plain":
                plain_parts.append(text)
            else:
                html_parts.append(_html_to_text(text))
    else:
        ctype = (msg.get_content_type() or "text/plain").lower()
        payload = msg.get_payload(decode=True)
        if payload is not None:
            text = _decode_payload_bytes(payload, msg.get_content_charset())
            if ctype == "text/html":
                html_parts.append(_html_to_text(text))
            else:
                plain_parts.append(text)
    if plain_parts and html_parts:
        # Combine plain + html so body recipient matching sees addresses
        # present only in HTML footers while keeping plain text first.
        plain_text = "\n".join(plain_parts).strip()
        html_text = "\n".join(html_parts).strip()
        if plain_text:
            return plain_text + "\n" + html_text if html_text and html_text != plain_text else plain_text
        return html_text
    if plain_parts:
        return "\n".join(plain_parts).strip()
    if html_parts:
        return "\n".join(html_parts).strip()
    return ""


def _headers_search_blob(msg):
    """Collect all recipient/forwarding header values into one searchable string."""
    pieces = []
    for name in _RECIPIENT_HEADERS:
        for raw_val in msg.get_all(name, []):
            pieces.append(_decode_mime_header(raw_val))
    subject = _decode_mime_header(msg.get("Subject", ""))
    if subject:
        pieces.append(subject)
    return "\n".join(pieces)


def _email_in_text(target_email, text):
    """Case-insensitive exact email token check inside headers or body text."""
    target = (target_email or "").strip().lower()
    if not target or not text:
        return False
    haystack = text.lower()
    if target not in haystack:
        return False
    pattern = r"(?<![a-z0-9._%+\-])" + re.escape(target) + r"(?![a-z0-9._%+\-])"
    return re.search(pattern, haystack) is not None


def _is_ignored_sender(from_header):
    lowered = (from_header or "").lower()
    return any(sender in lowered for sender in _IGNORED_SENDERS)


def _resolve_credentials(mailbox):
    """Resolve (master_email, app_password, host, port) for a mailbox dict."""
    master_email = (mailbox.get("master_email") or "").strip()
    host = (mailbox.get("imap_host") or DEFAULT_IMAP_HOST).strip() or DEFAULT_IMAP_HOST
    try:
        port = int(mailbox.get("imap_port") or DEFAULT_IMAP_PORT)
    except (TypeError, ValueError):
        port = DEFAULT_IMAP_PORT
    password = (mailbox.get("secret") or "").strip()
    if not password:
        import gmail_mode_store

        password = gmail_mode_store.load_master_app_password()
    if not master_email:
        import gmail_mode_store

        cfg = gmail_mode_store.load_config()
        master_email = (cfg.get("master_email") or "").strip()
    if not master_email or not password:
        raise RuntimeError(
            "Missing master Gmail address or App Password for IMAP."
        )
    # Strip spaces users often copy from Google's 16-char App Password display.
    password = re.sub(r"\s+", "", password)
    return master_email, password, host, port


def _open_imap(master_email, app_password, host=DEFAULT_IMAP_HOST, port=DEFAULT_IMAP_PORT):
    """Open an authenticated IMAP4_SSL connection or raise RuntimeError."""
    clean_password = re.sub(r"\s+", "", app_password or "")
    try:
        context = ssl.create_default_context()
        client = imaplib.IMAP4_SSL(
            host,
            port,
            ssl_context=context,
            timeout=IMAP_TIMEOUT_SECONDS,
        )
    except (OSError, socket.timeout, imaplib.IMAP4.error) as error:
        raise RuntimeError(
            f"Cannot connect to IMAP server {host}:{port}: {error}"
        ) from error
    try:
        status, data = client.login(master_email, clean_password)
        if status != "OK":
            raise RuntimeError(f"IMAP login failed: {data}")
    except imaplib.IMAP4.error as error:
        try:
            client.logout()
        except Exception:
            pass
        raise RuntimeError(
            f"IMAP login rejected for {master_email}. "
            f"Verify IMAP is enabled and App Password is valid ({error})."
        ) from error
    return client


def test_connection(
    master_email,
    app_password,
    host=DEFAULT_IMAP_HOST,
    port=DEFAULT_IMAP_PORT,
):
    """Verify master Gmail IMAP credentials and return INBOX message count."""
    master_email = (master_email or "").strip()
    if not master_email or "@" not in master_email:
        raise RuntimeError("Invalid master Gmail address.")
    if not (app_password or "").strip():
        raise RuntimeError("App Password is required.")
    client = _open_imap(master_email, app_password, host=host, port=port)
    try:
        status, data = client.select("INBOX", readonly=True)
        if status != "OK":
            raise RuntimeError(f"Cannot select INBOX: {data}")
        try:
            count = int((data[0] or b"0").decode("ascii", errors="ignore").strip())
        except (TypeError, ValueError, AttributeError):
            count = 0
        return {"ok": True, "inbox_count": count, "host": host, "port": port}
    finally:
        try:
            client.logout()
        except Exception:
            pass


def _parse_uid_from_fetch_meta(meta_bytes):
    text = (
        meta_bytes.decode("latin-1", errors="ignore")
        if isinstance(meta_bytes, (bytes, bytearray))
        else str(meta_bytes)
    )
    match = re.search(r"\bUID\s+(\d+)\b", text, re.IGNORECASE)
    return match.group(1) if match else ""


def _parse_size_from_fetch_meta(meta_bytes):
    text = (
        meta_bytes.decode("latin-1", errors="ignore")
        if isinstance(meta_bytes, (bytes, bytearray))
        else str(meta_bytes)
    )
    match = re.search(r"\bRFC822\.SIZE\s+(\d+)\b", text, re.IGNORECASE)
    return int(match.group(1)) if match else 0


def _recent_uids(client, max_scan=MAX_SCAN_MESSAGES):
    """Return up to max_scan newest UID strings from the selected folder."""
    status, data = client.uid("SEARCH", None, "ALL")
    if status != "OK" or not data or not data[0]:
        return []
    raw = data[0]
    if isinstance(raw, (bytes, bytearray)):
        tokens = raw.decode("ascii", errors="ignore").split()
    else:
        tokens = str(raw).split()
    if not tokens:
        return []
    recent = tokens[-max_scan:]
    recent.reverse()
    return recent


def _fetch_headers_batch(client, master_key, folder_label, uids):
    """Fetch and cache headers + size for uncached UIDs in a single round-trip."""
    missing = []
    with _CACHE_LOCK:
        for uid in uids:
            if (master_key, folder_label, uid) not in _MESSAGE_CACHE:
                missing.append(uid)
    if not missing:
        return
    uid_set = ",".join(missing)
    status, items = client.uid("FETCH", uid_set, "(UID RFC822.SIZE BODY.PEEK[HEADER])")
    if status != "OK" or not items:
        return
    for item in items:
        if not isinstance(item, tuple) or len(item) < 2:
            continue
        meta, raw_header = item[0], item[1]
        uid = _parse_uid_from_fetch_meta(meta)
        if not uid:
            continue
        size = _parse_size_from_fetch_meta(meta)
        msg = message_from_bytes(raw_header if isinstance(raw_header, (bytes, bytearray)) else bytes(raw_header))
        entry = {
            "subject": _decode_mime_header(msg.get("Subject", "")),
            "headers_blob": _headers_search_blob(msg),
            "from_lower": _decode_mime_header(msg.get("From", "")).lower(),
            "size": size,
            "body": "",
            "body_loaded": False,
        }
        with _CACHE_LOCK:
            _MESSAGE_CACHE[(master_key, folder_label, uid)] = entry


def _ensure_body_loaded(client, master_key, folder_label, uid):
    """Download full RFC822 body for one UID once and store in cache."""
    with _CACHE_LOCK:
        entry = _MESSAGE_CACHE.get((master_key, folder_label, uid))
        if entry is not None and entry.get("body_loaded"):
            return entry
    status, items = client.uid("FETCH", str(uid), "(UID BODY.PEEK[])")
    if status != "OK" or not items:
        return entry
    for item in items:
        if not isinstance(item, tuple) or len(item) < 2:
            continue
        raw_msg = item[1]
        msg = message_from_bytes(raw_msg if isinstance(raw_msg, (bytes, bytearray)) else bytes(raw_msg))
        body_text = _extract_body_text(msg)
        updated = {
            "subject": _decode_mime_header(msg.get("Subject", "")),
            "headers_blob": _headers_search_blob(msg),
            "from_lower": _decode_mime_header(msg.get("From", "")).lower(),
            "size": len(raw_msg) if isinstance(raw_msg, (bytes, bytearray)) else 0,
            "body": body_text,
            "body_loaded": True,
        }
        with _CACHE_LOCK:
            _MESSAGE_CACHE[(master_key, folder_label, uid)] = updated
        return updated
    return entry


def _scan_folder(client, master_key, imap_folder, folder_label, target_email):
    """Scan one IMAP folder and return newest-first matches for target_email."""
    try:
        status, _ = client.select(imap_folder, readonly=True)
    except imaplib.IMAP4.error:
        return []
    if status != "OK":
        return []
    uids = _recent_uids(client, max_scan=MAX_SCAN_MESSAGES)
    if not uids:
        return []
    _fetch_headers_batch(client, master_key, folder_label, uids)
    matches = []
    for uid in uids:
        with _CACHE_LOCK:
            entry = _MESSAGE_CACHE.get((master_key, folder_label, uid))
        if entry is None:
            continue
        if _is_ignored_sender(entry.get("from_lower", "")):
            continue
        matched = _email_in_text(target_email, entry.get("headers_blob", ""))
        if not matched:
            # Check body for regular forwarders that strip/rewrite headers.
            size = entry.get("size") or 0
            if size == 0 or size <= MAX_BODY_FETCH_BYTES:
                loaded = _ensure_body_loaded(client, master_key, folder_label, uid)
                if loaded is not None:
                    entry = loaded
                    matched = _email_in_text(target_email, entry.get("body", ""))
        if matched:
            matches.append(
                {
                    "id": f"{folder_label}:{uid}",
                    "subject": entry.get("subject") or "",
                }
            )
    return matches


def list_messages(mailbox):
    """Return matching messages in the master Gmail for mailbox['email'], newest first."""
    target_email = (mailbox.get("email") or "").strip()
    if not target_email:
        return []
    master_email, app_password, host, port = _resolve_credentials(mailbox)
    master_key = master_email.lower()
    client = _open_imap(master_email, app_password, host=host, port=port)
    try:
        matches = _scan_folder(client, master_key, "INBOX", "INBOX", target_email)
        for spam_folder in _SPAM_FOLDER_CANDIDATES:
            spam_matches = _scan_folder(
                client, master_key, spam_folder, "SPAM", target_email
            )
            if spam_matches:
                matches.extend(spam_matches)
                break
        return matches
    except (OSError, socket.timeout, imaplib.IMAP4.error) as error:
        raise RuntimeError(f"IMAP error while listing messages: {error}") from error
    finally:
        try:
            client.logout()
        except Exception:
            pass


def read_message(mailbox, message_id):
    """Return decoded plain text body of a matched message."""
    raw_id = str(message_id or "").strip()
    if ":" in raw_id:
        folder_label, uid = raw_id.split(":", 1)
    else:
        folder_label, uid = "INBOX", raw_id
    master_email, app_password, host, port = _resolve_credentials(mailbox)
    master_key = master_email.lower()
    with _CACHE_LOCK:
        cached = _MESSAGE_CACHE.get((master_key, folder_label, uid))
        if cached is not None and cached.get("body_loaded"):
            return cached.get("body") or ""
    client = _open_imap(master_email, app_password, host=host, port=port)
    try:
        folders = ["INBOX"] if folder_label == "INBOX" else list(_SPAM_FOLDER_CANDIDATES)
        for folder in folders:
            try:
                status, _ = client.select(folder, readonly=True)
            except imaplib.IMAP4.error:
                continue
            if status != "OK":
                continue
            entry = _ensure_body_loaded(client, master_key, folder_label, uid)
            if entry is not None:
                return entry.get("body") or ""
        return ""
    except (OSError, socket.timeout, imaplib.IMAP4.error) as error:
        raise RuntimeError(f"IMAP error while reading message {raw_id}: {error}") from error
    finally:
        try:
            client.logout()
        except Exception:
            pass


def clear_cache():
    """Clear the in-memory IMAP message cache."""
    with _CACHE_LOCK:
        _MESSAGE_CACHE.clear()
