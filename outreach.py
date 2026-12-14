import os
import re
import sys
import json
import urllib.parse
import urllib.request
import time
import smtplib
import imaplib
import email as email_lib
from email import policy as email_policy
from email.utils import parseaddr
from datetime import datetime, timezone, timedelta
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
from email.utils import formataddr, formatdate, make_msgid

import gspread
from gspread.utils import rowcol_to_a1
from google.oauth2.service_account import Credentials
from google import genai
from google.genai import types as genai_types

# --- ตั้งค่าพื้นฐาน ---
TH_TZ = timezone(timedelta(hours=7))
NOW = datetime.now(TH_TZ)
TODAY_STR = NOW.strftime("%Y-%m-%d")


def _env(name):
    return (os.environ.get(name) or "").strip()


def _env_flag(name):
    return _env(name).lower() in {"1", "true", "yes", "y"}


def _int_env(name, default):
    try:
        return int(_env(name)) if _env(name) else default
    except ValueError:
        print(f"[WARN] {name}={_env(name)!r} ไม่ใช่ตัวเลข ใช้ค่าเริ่มต้น {default}")
        return default


# DRY_RUN=true : ร่างอีเมลด้วย Gemini แล้วแสดงผลใน log เท่านั้น
#                ไม่ส่งเมลจริง ไม่แก้ชีต ไม่หน่วงเวลา
DRY_RUN = _env_flag("DRY_RUN")

# TEST_EMAIL=อีเมล : ร่างเมลจริงจากแถวแรกที่ส่งได้ 1 ฉบับ แต่ส่งไปที่อีเมลนี้แทน
#                    ไม่แก้ชีต ไม่ส่งรายงาน (ใช้ทดสอบว่า SMTP/Gemini/ลิงก์หรือ PDF ใช้งานได้)
TEST_EMAIL = _env("TEST_EMAIL")
if TEST_EMAIL:
    DRY_RUN = False

# REPLIES_ONLY=true : ตรวจอีเมลตอบกลับอย่างเดียว (รันทุกวัน) ไม่ส่งเมลหาลูกค้า
REPLIES_ONLY = _env_flag("REPLIES_ONLY")

# DAILY_LIMIT : จำนวนอีเมลสูงสุดต่อรอบ (ค่าเริ่มต้น 15 ปรับได้ไม่เกิน 20)
DAILY_LIMIT_CAP = 20
DAILY_LIMIT = max(1, min(_int_env("DAILY_LIMIT", 15), DAILY_LIMIT_CAP))
if _int_env("DAILY_LIMIT", 15) > DAILY_LIMIT_CAP:
    print(f"[WARN] DAILY_LIMIT เกินเพดาน จึงใช้ {DAILY_LIMIT_CAP} ฉบับต่อรอบ")
MAX_EMAILS_PER_RUN = 1 if TEST_EMAIL else (min(DAILY_LIMIT, 3) if DRY_RUN else DAILY_LIMIT)

# DELAY_SECONDS : หน่วงเวลาระหว่างฉบับ (ค่าเริ่มต้น 20 วินาที)
DELAY_SECONDS = max(0, _int_env("DELAY_SECONDS", 20))
MAX_CONSECUTIVE_FAILURES = 3  # พลาดติดกันกี่ครั้งให้หยุดทั้งหมด (กันบัญชีเมลโดนล็อก)
MAX_ROW_ATTEMPTS = 3  # แถวที่ส่งพลาดครบกี่ครั้งแล้วให้ข้าม (กันแถวเสียวนกินโควตาทุกวัน)
SMTP_TIMEOUT = 60

# ลิงก์โบรชัวร์สำหรับเทศบาล / อปท. (ส่งเป็นลิงก์ ไม่แนบ PDF)
MUNI_BROCHURE_URL = (
    _env("MUNI_BROCHURE_URL")
    or "https://drive.google.com/file/d/1E7bsM2mKjVwtIeV9JokO9_4WOmn6_Alb/view"
)

# ไฟล์ PDF สำหรับโรงเรียน: แนบทุกไฟล์ .pdf ที่อยู่ใน root ของ repo (ไฟล์ company_profile มาก่อนเสมอ)
PROFILE_PDF_NAMES = ["company_profile.pdf.pdf", "company_profile.pdf"]
PROFILE_DISPLAY_NAME = "เกี่ยวกับ Seedling - ต้นกล้าสัมพันธ์.pdf"
SENDER_NAME = _env("SENDER_NAME") or "Seedling - ต้นกล้าสัมพันธ์"

GEMINI_TIMEOUT_MS = 120_000  # กัน Gemini ค้างนานจนงานโดน GitHub ตัดทิ้ง
GEMINI_GENERATE_ATTEMPTS = 3  # ร่างใหม่ได้กี่ครั้งถ้าผลลัพธ์ใช้ไม่ได้

# คำสำคัญสำหรับตรวจจับว่าแถวนี้เป็น เทศบาล / อบต. / อปท. (ยกเว้นแถวที่ขึ้นต้นด้วย "โรงเรียน")
MUNICIPALITY_KEYWORDS = (
    "เทศบาล", "อบต", "องค์การบริหารส่วนตำบล",
    "อบจ", "องค์การบริหารส่วนจังหวัด",
    "กองการศึกษา", "สำนักการศึกษา", "อปท",
)

SKIP_STATUSES = {
    "replied", "booked", "unsubscribed",
    "bounced", "invalid", "do not contact", "dnc",
    # สถานะภาษาไทยที่อาจพิมพ์ลงชีตเอง
    "ตอบกลับแล้ว", "จองแล้ว", "ยกเลิก", "ยกเลิกรับข่าวสาร",
    "ห้ามติดต่อ", "อีเมลตีกลับ", "อีเมลผิด",
}
REQUIRED_COLUMNS = ["School_Name", "Email", "Status", "Sent_Date"]
OPTIONAL_COLUMNS = ["Level", "Target_Camp", "Province", "Notes"]
EMAIL_RE = re.compile(r"^[^@\s,;<>]+@[^@\s,;<>]+\.[^@\s,;<>]+$")
# ตัวอักษรล่องหนที่มักติดมาตอนคัดลอกอีเมลจากเว็บ
INVISIBLE_RE = re.compile(r"[\u200b-\u200d\ufeff\u2060\u00ad]")
# ข้อความเติมคำที่ AI ชอบใส่ไว้ เช่น [ชื่อผู้รับ], [Your Name], <ชื่อโรงเรียน>
PLACEHOLDER_RE = re.compile(r"\[[^\]\n]{1,40}\]|<[^>\n]{1,40}>|\{[^}\n]{1,40}\}|X{3,}")

# ข้อความส่วนท้ายที่ต้องตรงตัวเสมอ -> ต่อท้ายด้วยโค้ด ไม่ให้ AI เขียนเอง
PROMO_TEXT = (
    "✨ สิทธิพิเศษสำหรับสถานศึกษา: เพียงแจ้งข้อความว่า 'มาจากน้องกาย' "
    "เมื่อติดต่อสอบถามหรือขอใบเสนอราคา รับส่วนลดพิเศษทันที"
)
PROMO_TEXT_MUNI = (
    "✨ สิทธิพิเศษสำหรับหน่วยงานและสถานศึกษาในสังกัด: เพียงแจ้งข้อความว่า 'มาจากน้องกาย' "
    "เมื่อติดต่อสอบถามหรือขอใบเสนอราคา รับส่วนลดพิเศษทันที"
)
# ข้อความสิทธิพิเศษรุ่นเก่า (เมลที่เคยส่งไปแล้ว) ใช้ตัดออกตอนตรวจเมลตอบกลับ
LEGACY_PROMO_TEXT = (
    "✨ สิทธิพิเศษสำหรับสถานศึกษา: เพียงแจ้งข้อความว่า 'มาจากน้องกาย' "
    "เมื่อติดต่อสอบถามหรือขอใบเสนอราคา รับส่วนลดพิเศษสำหรับโครงการของท่านทันที"
)
SIGNATURE_TEXT = (
    "ขอแสดงความนับถือ\n"
    "ทีมงาน Seedling – ต้นกล้าสัมพันธ์\n"
    "โทร: 082-885-0678 | LINE ID: 0833291216\n"
    "แอดไลน์ (LINE OA): https://lin.ee/RY8sAYn\n"
    "Facebook: Seedling-ต้นกล้าสัมพันธ์ | TikTok: seedling_ต้นกล้ากลุ่มสัมพันธ์\n"
    "เว็บไซต์: https://seedling-th.com/"
)
UNSUBSCRIBE_TEXT = (
    "หากท่านไม่ประสงค์รับข้อมูลข่าวสารจากเรา กรุณาตอบกลับอีเมลฉบับนี้ด้วยข้อความ "
    "\"ยกเลิกรับข่าวสาร\" เราจะไม่ส่งข้อมูลให้ท่านอีก"
)


class SheetWriteError(Exception):
    """ส่งเมลสำเร็จแล้ว แต่บันทึกลง Google Sheets ไม่สำเร็จ"""


class FatalSendError(Exception):
    """ปัญหาที่ส่งฉบับไหนก็ไม่ผ่าน (เช่น รหัสผ่าน SMTP ผิด) -> ต้องหยุดทันที"""


def is_municipality(name):
    """ตรวจว่าเป็น เทศบาล / อบต. / อบจ. / สำนักหรือกองการศึกษา หรือไม่
    (ถ้าขึ้นต้นด้วย 'โรงเรียน' เช่น โรงเรียนเทศบาล 1 จะนับเป็นโรงเรียน ไม่ใช่สำนักงานเทศบาล)"""
    text = str(name or "").strip()
    if text.startswith("โรงเรียน"):
        return False
    return any(kw in text for kw in MUNICIPALITY_KEYWORDS)


def clean_email(value):
    v = INVISIBLE_RE.sub("", str(value)).strip().strip("<>").strip()
    if v.lower().startswith("mailto:"):
        v = v[7:].strip()
    return v


def sender_address():
    """ที่อยู่ผู้ส่ง: ใช้ SENDER_EMAIL ถ้ามี (กรณี SMTP_USER ไม่ใช่อีเมล เช่น SendGrid)"""
    return _env("SENDER_EMAIL") or _env("SMTP_USER")


# --- ตรวจอีเมลตอบกลับ (IMAP) ---
REPLY_LOOKBACK_DAYS = 14
REPLY_MAX_MESSAGES = 300
UNSUB_WORDS = ("ยกเลิกรับข่าวสาร", "ยกเลิกการรับข่าวสาร", "ไม่ประสงค์รับ", "unsubscribe")
BOUNCE_SENDERS = ("mailer-daemon", "postmaster", "mail-daemon")
BOUNCE_SUBJECT_RE = re.compile(
    r"undeliver|delivery status notification|delivery failure|mail delivery failed|"
    r"returned mail|failure notice|ส่งไม่สำเร็จ",
    re.IGNORECASE,
)
AUTO_REPLY_SUBJECT_RE = re.compile(
    r"automatic reply|auto.?reply|out of (the )?office|ตอบกลับอัตโนมัติ|ไม่อยู่ที่สำนักงาน",
    re.IGNORECASE,
)
DSN_RCPT_RE = re.compile(r"(?:Final|Original)-Recipient:\s*rfc822;\s*<?([^\s>;]+)", re.IGNORECASE)
QUOTE_HEADER_RE = re.compile(
    r"^\s*(On .{0,200}wrote:|เมื่อ.{0,200}เขียนว่า|-{2,}\s*Original Message|_{5,}|"
    r"From:\s|จาก:\s|ผู้ส่ง:\s)",
    re.IGNORECASE | re.MULTILINE,
)
_MONTHS_EN = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split()
# สถานะที่ห้ามเขียนทับเมื่อพบอีเมลตอบกลับ/ตีกลับ
FINAL_STATUSES = {"booked", "จองแล้ว", "do not contact", "dnc", "ห้ามติดต่อ"}
UNSUB_STATUSES = {"unsubscribed", "ยกเลิก", "ยกเลิกรับข่าวสาร"}


def imap_host():
    """IMAP_HOST ถ้าตั้งไว้ ไม่งั้นเดาจาก SMTP_HOST (smtp.xxx -> imap.xxx)"""
    host = _env("IMAP_HOST")
    if host:
        return host
    smtp = _env("SMTP_HOST")
    if smtp.lower().startswith("smtp."):
        return "imap." + smtp[5:]
    return smtp


def fetch_recent_messages():
    """ดึงเมลใน INBOX ย้อนหลัง REPLY_LOOKBACK_DAYS วัน แบบอ่านอย่างเดียว
    (ไม่ทำให้เมลกลายเป็น 'อ่านแล้ว')"""
    host = imap_host()
    port = int(_env("IMAP_PORT") or "993")
    user = _env("IMAP_USER") or _env("SMTP_USER")
    password = os.environ.get("IMAP_PASS") or os.environ.get("SMTP_PASS") or ""
    since_day = NOW - timedelta(days=REPLY_LOOKBACK_DAYS)
    since = f"{since_day.day:02d}-{_MONTHS_EN[since_day.month - 1]}-{since_day.year}"
    try:
        conn = imaplib.IMAP4_SSL(host, port, timeout=60)
    except OSError as e:
        raise RuntimeError(f"ต่อเซิร์ฟเวอร์อ่านเมล {host}:{port} ไม่ได้ (ตั้ง IMAP_HOST ให้ถูก): {e}")
    try:
        try:
            conn.login(user, password)
        except imaplib.IMAP4.error as e:
            raise RuntimeError(f"ล็อกอินอ่านเมลไม่ผ่าน (เปิด IMAP หรือยัง?): {e}")
        conn.select("INBOX", readonly=True)
        typ, data = conn.search(None, "SINCE", since)
        if typ != "OK":
            raise RuntimeError(f"ค้นหาเมลไม่สำเร็จ: {data}")
        messages = []
        for num in data[0].split()[-REPLY_MAX_MESSAGES:]:
            typ, parts = conn.fetch(num, "(BODY.PEEK[])")
            raw = next((p[1] for p in parts if isinstance(p, tuple)), None)
            if typ == "OK" and raw:
                messages.append(raw)
        return messages
    finally:
        try:
            conn.logout()
        except Exception:
            pass


def _message_text(msg):
    try:
        part = msg.get_body(preferencelist=("plain", "html"))
        if part is None:
            return ""
        text = part.get_content()
        if part.get_content_type() == "text/html":
            text = re.sub(r"(?is)<(script|style).*?</\1>", " ", text)
            text = re.sub(r"<br\s*/?>|</p>|</div>", "\n", text, flags=re.I)
            text = re.sub(r"<[^>]+>", " ", text)
        return text
    except Exception:
        return ""


def _own_reply_text(text):
    """ตัดส่วนที่อ้างอิง (quote) เมลเดิมของเราออก เหลือเฉพาะที่ปลายทางเขียนเอง
    สำคัญ: เมลเราเองมีคำว่า 'ยกเลิกรับข่าวสาร' อยู่ท้ายเมล ห้ามนับว่าเป็นคำขอยกเลิก"""
    lines = [l for l in text.splitlines() if not l.lstrip().startswith(">")]
    text = "\n".join(lines)
    m = QUOTE_HEADER_RE.search(text)
    if m:
        text = text[: m.start()]
    flat = re.sub(r"\s+", " ", text)
    for own in (UNSUBSCRIBE_TEXT, PROMO_TEXT, PROMO_TEXT_MUNI, LEGACY_PROMO_TEXT):
        flat = flat.replace(re.sub(r"\s+", " ", own), " ")
    # ตัดตั้งแต่ลายเซ็นของเราเป็นต้นไป (เมลเดิมที่แนบมาโดยไม่มีเครื่องหมาย quote)
    sig = re.sub(r"\s+", " ", SIGNATURE_TEXT)[:40]
    if sig in flat:
        flat = flat[: flat.index(sig)]
    return flat.strip()


def classify_message(raw, known_emails):
    """คืนค่า list ของ (อีเมลปลายทาง, ประเภท, หัวข้อ, ข้อความย่อ)
    ประเภท: bounced / unsubscribed / replied"""
    msg = email_lib.message_from_bytes(raw, policy=email_policy.default)
    sender = parseaddr(str(msg.get("From", "")))[1].lower()
    subject = re.sub(r"\s+", " ", str(msg.get("Subject", ""))).strip()
    local = sender.split("@")[0]

    # 1) เมลตีกลับ
    if local in BOUNCE_SENDERS or BOUNCE_SUBJECT_RE.search(subject):
        raw_text = raw.decode("utf-8", "replace")
        if re.search(r"Action:\s*delayed", raw_text, re.I) and not re.search(
            r"Action:\s*failed", raw_text, re.I
        ):
            return []  # แค่ส่งช้า ยังไม่ใช่ตีกลับ
        rcpts = {r.lower() for r in DSN_RCPT_RE.findall(raw_text)}
        if not rcpts:
            low = raw_text.lower()
            rcpts = {e for e in known_emails if e in low}
        return [(r, "bounced", subject, "") for r in rcpts if r in known_emails]

    if sender not in known_emails:
        return []

    # 2) ตอบกลับอัตโนมัติ (ลาพัก/ไม่อยู่) -> ไม่นับ
    auto = str(msg.get("Auto-Submitted", "no")).lower()
    if (auto and auto != "no") or msg.get("X-Autoreply") or msg.get("X-Autorespond") \
            or AUTO_REPLY_SUBJECT_RE.search(subject):
        return []

    own = _own_reply_text(_message_text(msg))
    check = f"{subject} {own}".lower()
    if any(w.lower() in check for w in UNSUB_WORDS):
        return [(sender, "unsubscribed", subject, own[:300])]
    return [(sender, "replied", subject, own[:300])]


def process_replies(sheet, rows, status_col):
    """อ่านเมลตอบกลับ แล้วอัปเดต Status ในชีต (และใน rows ที่อยู่ในหน่วยความจำ)
    คืนค่า list ของ dict สำหรับใส่ในรายงาน"""
    by_email = {}
    for idx, row in rows:
        if row["Email"]:
            by_email.setdefault(row["Email"].lower(), []).append((idx, row))

    found = {}
    for raw in fetch_recent_messages():
        try:
            results = classify_message(raw, by_email)
        except Exception as e:
            print(f"[WARN] อ่านเมลฉบับหนึ่งไม่ได้: {e}")
            continue
        for addr, kind, subject, snippet in results:
            # ถ้าเจอหลายฉบับ ให้ 'ยกเลิก' ชนะ 'ตอบกลับ'
            rank = {"replied": 1, "bounced": 2, "unsubscribed": 3}
            if addr not in found or rank[kind] > rank[found[addr][0]]:
                found[addr] = (kind, subject, snippet)

    changes, cell_updates = [], []
    for addr, (kind, subject, snippet) in found.items():
        for idx, row in by_email[addr]:
            current = row["Status"].strip().lower()
            if current in FINAL_STATUSES or current in UNSUB_STATUSES:
                continue
            if kind == "replied" and current in SKIP_STATUSES:
                continue
            if kind == "bounced" and current in SKIP_STATUSES:
                continue
            new_status = {"replied": "Replied", "bounced": "Bounced",
                          "unsubscribed": "Unsubscribed"}[kind]
            row["Status"] = new_status
            cell_updates.append(
                {"range": rowcol_to_a1(idx, status_col), "values": [[new_status]]}
            )
            changes.append({"row": idx, "school": row["School_Name"], "email": addr,
                            "kind": kind, "subject": subject, "snippet": snippet})

    if cell_updates and not DRY_RUN:
        last = None
        for attempt in range(1, 4):
            try:
                sheet.batch_update(cell_updates, value_input_option="RAW")
                break
            except Exception as e:
                last = e
                time.sleep(5 * attempt)
        else:
            raise SheetWriteError(f"บันทึกสถานะจากเมลตอบกลับไม่สำเร็จ: {last}")
    for c in changes:
        print(f"[REPLY] แถว {c['row']} {c['school']} <{c['email']}> -> {c['kind']}")
    return changes


def format_reply_changes(changes):
    out = []
    replied = [c for c in changes if c["kind"] == "replied"]
    if replied:
        out.append(f"🔔 มีหน่วยงาน/โรงเรียนตอบกลับ ({len(replied)} แห่ง) — กรุณาตอบกลับด้วยตนเอง:")
        for c in replied:
            out.append(f"- {c['school']} <{c['email']}>\n  หัวข้อ: {c['subject']}\n"
                       f"  ข้อความ: {c['snippet'] or '(ไม่มีข้อความ)'}")
    unsub = [c for c in changes if c["kind"] == "unsubscribed"]
    if unsub:
        out.append(f"🚫 ขอยกเลิกรับข่าวสาร ({len(unsub)} แห่ง) — ตั้ง Status=Unsubscribed ให้แล้ว:")
        out += [f"- {c['school']} <{c['email']}>" for c in unsub]
    bounced = [c for c in changes if c["kind"] == "bounced"]
    if bounced:
        out.append(f"📭 เมลตีกลับ ({len(bounced)} แห่ง) — ตั้ง Status=Bounced ให้แล้ว "
                   "ควรหาอีเมลใหม่ของหน่วยงานเหล่านี้:")
        out += [f"- {c['school']} <{c['email']}>" for c in bounced]
    return "\n".join(out)


# --- แจ้งเตือนผ่าน Telegram ---
TELEGRAM_MAX_CHARS = 3900  # Telegram จำกัด 4096 ตัวอักษรต่อข้อความ


def _telegram_api(method, params):
    token = _env("TELEGRAM_BOT_TOKEN")
    url = f"https://api.telegram.org/bot{token}/{method}"
    data = urllib.parse.urlencode(params).encode()
    try:
        with urllib.request.urlopen(url, data=data, timeout=30) as resp:
            out = json.loads(resp.read().decode())
    except urllib.error.HTTPError as e:
        detail = e.read().decode(errors="replace")[:200]
        raise RuntimeError(f"Telegram ตอบ {e.code}: {detail}") from None
    if not out.get("ok"):
        raise RuntimeError(f"Telegram ตอบผิดพลาด: {out.get('description')}")
    return out["result"]


def telegram_chat_id():
    """ใช้ TELEGRAM_CHAT_ID ถ้าตั้งไว้ ไม่งั้นหาจากข้อความล่าสุดที่มีคนทักบอท
    (Telegram เก็บไว้ให้แค่ 24 ชม. จึงควรนำเลขที่ได้ไปตั้งเป็น secret)"""
    chat_id = _env("TELEGRAM_CHAT_ID")
    if chat_id:
        return chat_id
    for upd in reversed(_telegram_api("getUpdates", {"limit": 100})):
        chat = (upd.get("message") or upd.get("my_chat_member") or {}).get("chat") or {}
        if chat.get("type") == "private" and chat.get("id"):
            found = str(chat["id"])
            print(f"[TELEGRAM] พบ chat ID {found} -> ตั้งเป็น secret TELEGRAM_CHAT_ID")
            return found
    raise RuntimeError(
        "ยังไม่รู้ว่าจะส่ง Telegram ไปที่ไหน: ทักบอทใน Telegram 1 ครั้ง "
        "หรือตั้ง secret TELEGRAM_CHAT_ID"
    )


def send_telegram(text):
    """ส่งข้อความเข้า Telegram (ถ้าไม่ได้ตั้ง TELEGRAM_BOT_TOKEN จะข้ามไปเงียบๆ)
    คืนค่า True ถ้าส่งแล้ว"""
    if not _env("TELEGRAM_BOT_TOKEN"):
        return False
    if len(text) > TELEGRAM_MAX_CHARS:
        text = text[:TELEGRAM_MAX_CHARS] + "\n… (ดูฉบับเต็มในอีเมลรายงาน)"
    _telegram_api("sendMessage", {
        "chat_id": telegram_chat_id(),
        "text": text,
        "disable_web_page_preview": "true",
    })
    return True


# --- ไฟล์ PDF ที่แนบไปกับอีเมล (ใช้สำหรับแถวโรงเรียน) ---
def find_pdfs():
    """ไฟล์ .pdf ทั้งหมดใน root ของ repo โดยไฟล์ company_profile มาก่อน"""
    found = sorted(
        p for p in os.listdir(".") if p.lower().endswith(".pdf") and os.path.isfile(p)
    )
    profile = [p for p in PROFILE_PDF_NAMES if p in found][:1]
    others = [p for p in found if p not in PROFILE_PDF_NAMES]
    return profile + others


def pdf_display_name(path):
    if path in PROFILE_PDF_NAMES:
        return PROFILE_DISPLAY_NAME
    return path[:-4] if path.lower().endswith(".pdf.pdf") else path


def attachment_note():
    """ข้อความที่บอกผู้รับโรงเรียนว่าแนบอะไรไป (ไม่อ้างถึงไฟล์ที่ไม่ได้แนบจริง)"""
    if len(find_pdfs()) >= 2 or _env_flag("PDF_HAS_COURSE_SAMPLES"):
        return "ไฟล์ Company Profile และตัวอย่างหลักสูตร (PDF)"
    return "ไฟล์ Company Profile (PDF)"


def check_config():
    """ตรวจค่าตั้งค่าก่อนเริ่ม จะได้ไม่ร่างเมลด้วย Gemini ไปเปล่าๆ แล้วค่อยพัง"""
    problems = []
    needed = ["GOOGLE_CREDENTIALS_JSON", "SPREADSHEET_ID", "GEMINI_API_KEY"]
    if not DRY_RUN:
        needed += ["SMTP_HOST", "SMTP_USER", "SMTP_PASS"]
    for name in needed:
        if not _env(name):
            problems.append(f"ยังไม่ได้ตั้งค่า secret {name}")
    port = _env("SMTP_PORT")
    if port and not port.isdigit():
        problems.append(f"SMTP_PORT ต้องเป็นตัวเลข (ตอนนี้: {port!r})")
    if not DRY_RUN and _env("SMTP_USER") and not EMAIL_RE.match(sender_address()):
        problems.append(
            "SMTP_USER ไม่ใช่อีเมล กรุณาตั้ง SENDER_EMAIL เป็นอีเมลผู้ส่ง"
        )
    report = _env("REPORT_EMAIL")
    if report and not EMAIL_RE.match(clean_email(report)):
        problems.append(f"REPORT_EMAIL ไม่ถูกรูปแบบ ({report})")
    if not find_pdfs():
        print("[WARN] ไม่พบไฟล์ .pdf ใน root ของ repo (จะส่งได้เฉพาะแถวเทศบาลที่ใช้ลิงก์)")
    if TEST_EMAIL and not EMAIL_RE.match(TEST_EMAIL):
        problems.append(f"TEST_EMAIL ไม่ถูกรูปแบบ ({TEST_EMAIL})")
    if problems:
        raise RuntimeError("ตั้งค่าไม่ครบ: " + "; ".join(problems))


# --- เลือกธีมค่ายตามเดือน ---
def get_monthly_theme(month_num):
    if month_num in [4, 5]:
        return "ค่ายปฐมนิเทศ (ม.1/ม.4), กิจกรรมละลายพฤติกรรม และ Team Building"
    elif month_num in [7, 8]:
        return "ค่ายวิทย์-คณิต, STEM และค่ายวิชาการ (เน้นปรับหลักสูตรได้ตามงบประมาณก่อนปิดปีงบ)"
    elif month_num in [10, 11]:
        return "ค่ายวิชาการช่วงปิดเทอม 1, ค่ายห้องเรียนพิเศษ และพัฒนาภาวะผู้นำ"
    elif month_num in [12, 1, 2]:
        return "ค่ายติวเข้มโค้งสุดท้าย O-NET / TGAT / TPAT Bootcamp"
    elif month_num == 3:
        return "ค่ายปิดเทอมใหญ่, ค่ายปรับพื้นฐาน และกิจกรรมนันทนาการ"
    else:
        return "ค่ายวิชาการ, วิทย์-คณิต และกิจกรรมพัฒนาทักษะผู้เรียน (Active Learning)"


# --- เชื่อมต่อ Google Sheets ---
def connect_sheets():
    try:
        creds_dict = json.loads(_env("GOOGLE_CREDENTIALS_JSON"))
    except json.JSONDecodeError as e:
        raise RuntimeError(f"GOOGLE_CREDENTIALS_JSON ไม่ใช่ JSON ที่ถูกต้อง: {e}")
    scopes = ["https://www.googleapis.com/auth/spreadsheets"]
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    client = gspread.authorize(creds)
    book = client.open_by_key(_env("SPREADSHEET_ID"))
    try:
        return book.worksheet("Leads")
    except gspread.exceptions.WorksheetNotFound:
        names = [w.title for w in book.worksheets()]
        raise RuntimeError(f"ไม่พบแท็บชื่อ 'Leads' ในชีต (มีแท็บ: {names})")


def _batch_update(sheet, updates):
    """เขียนหลายช่องในคำสั่งเดียว แบบ RAW (เก็บเป็นข้อความ ไม่ให้ Sheets แปลงค่า)
    และลองซ้ำเมื่อพลาด"""
    last = None
    for attempt in range(1, 4):
        try:
            sheet.batch_update(updates, value_input_option="RAW")
            return
        except Exception as e:
            last = e
            time.sleep(5 * attempt)
    raise SheetWriteError(str(last))


def mark_sent(sheet, row_idx, status_col, date_col, notes_col=None, notes_value=None):
    """ส่งสำเร็จ -> ตั้ง Status=Sent + Sent_Date ทันที (ทีละแถว)
    ถ้าแถวนี้เคยมี ERROR ใน Notes ให้ล้างเฉพาะส่วน ERROR ออก"""
    updates = [
        {"range": rowcol_to_a1(row_idx, status_col), "values": [["Sent"]]},
        {"range": rowcol_to_a1(row_idx, date_col), "values": [[TODAY_STR]]},
    ]
    if notes_col and notes_value is not None:
        updates.append({"range": rowcol_to_a1(row_idx, notes_col), "values": [[notes_value]]})
    _batch_update(sheet, updates)


# --- บันทึก Error ลงคอลัมน์ Notes ---
ERROR_SEG_RE = re.compile(r"(?:\s*\|\s*)?ERROR\[(\d+)\].*$", re.DOTALL)


def note_attempts(notes):
    m = ERROR_SEG_RE.search(notes or "")
    return int(m.group(1)) if m else 0


def note_without_error(notes):
    return ERROR_SEG_RE.sub("", notes or "").strip()


def build_error_note(existing, attempts, err):
    base = note_without_error(existing)
    msg = re.sub(r"\s+", " ", str(err)).strip()[:150]
    seg = f"ERROR[{attempts}] {TODAY_STR}: {msg}"
    return f"{base} | {seg}" if base else seg


def write_error_note(sheet, row_idx, notes_col, existing, err):
    """บันทึกสาเหตุที่ส่งไม่สำเร็จลง Notes (พลาดก็แค่เตือน ไม่ให้ระบบล้ม)"""
    if not notes_col or DRY_RUN or TEST_EMAIL:
        return
    note = build_error_note(existing, note_attempts(existing) + 1, err)
    try:
        sheet.batch_update(
            [{"range": rowcol_to_a1(row_idx, notes_col), "values": [[note]]}],
            value_input_option="RAW",
        )
    except Exception as e:
        print(f"[WARN] บันทึก Notes แถว {row_idx} ไม่สำเร็จ: {e}")


# --- Gemini ---
_dead_models = set()  # โมเดลที่ตอบ 404 ในรอบนี้ ไม่ต้องลองซ้ำทุกฉบับ


def _model_candidates():
    primary = _env("GEMINI_MODEL") or "gemini-2.5-flash"
    out = []
    for m in (primary, "gemini-2.5-flash", "gemini-3.5-flash"):
        if m not in out and m not in _dead_models:
            out.append(m)
    return out


_gemini_client = None


def _client():
    global _gemini_client
    if _gemini_client is None:
        _gemini_client = genai.Client(
            api_key=_env("GEMINI_API_KEY"),
            http_options=genai_types.HttpOptions(timeout=GEMINI_TIMEOUT_MS),
        )
    return _gemini_client


def call_gemini(prompt):
    """เรียก Gemini ให้ตอบเป็น JSON (response_mime_type=application/json)"""
    client = _client()
    config = genai_types.GenerateContentConfig(response_mime_type="application/json")
    last = None
    for model in _model_candidates():
        for attempt in range(1, 4):
            try:
                response = client.models.generate_content(
                    model=model, contents=prompt, config=config
                )
                text = (response.text or "").strip()
                if not text:
                    raise ValueError("Gemini ตอบกลับว่างเปล่า")
                return text
            except Exception as e:
                last = e
                msg = str(e)
                if "404" in msg or "NOT_FOUND" in msg or "no longer available" in msg:
                    print(f"[WARN] โมเดล {model} ใช้ไม่ได้ ลองตัวถัดไป: {e}")
                    _dead_models.add(model)
                    break
                if "API_KEY_INVALID" in msg or "PERMISSION_DENIED" in msg or "401" in msg:
                    raise FatalSendError(f"GEMINI_API_KEY ใช้ไม่ได้: {e}")
                if attempt < 3:
                    time.sleep(10 * attempt)
    raise RuntimeError(f"เรียก Gemini ไม่สำเร็จ: {last}")


SUBJECT_RE = re.compile(
    r"^[\s#>*_`\-]*(?:SUBJECT|หัวข้อ(?:อีเมล)?)\s*[*_]*\s*[:：]\s*[*_]*\s*(.+?)[\s*_]*$",
    re.IGNORECASE,
)


def clean_draft(subject, body, school_name, is_muni=False):
    """ทำความสะอาดและตรวจร่างอีเมลที่ AI เขียน (ใช้ร่วมกันทั้งแบบ JSON และข้อความล้วน)"""
    subject = str(subject or "")
    body = re.sub(r"\*\*|__", "", str(body or "")).strip()

    # ถ้าโมเดลเขียนส่วนท้ายมาเอง ให้ตัดทิ้ง (โค้ดจะต่อท้ายให้เอง)
    for marker in (
        "ขอแสดงความนับถือ",
        "ด้วยความเคารพ",
        "สิทธิพิเศษสำหรับสถานศึกษา",
        "สิทธิพิเศษสำหรับหน่วยงาน",
        "ดูเอกสารเสนอโครงการและโบรชัวร์",
    ):
        idx = body.find(marker)
        if idx != -1:
            body = body[:idx]
    body = body.rstrip(" ✨📄\n-—_*")
    body = re.sub(r"\n{3,}", "\n\n", body)

    subject = re.sub(r"\s+", " ", re.sub(r"\*\*|__", "", subject)).strip(" \"'“”")[:150]
    if not subject:
        if is_muni:
            subject = f"เสนอโครงการค่ายพัฒนาผู้เรียนสำหรับโรงเรียนในสังกัด {school_name}"
        else:
            subject = f"เสนอโครงการจัดค่ายและกิจกรรมพัฒนาผู้เรียนสำหรับ {school_name}"
    if len(body) < 80:
        raise ValueError(f"เนื้อหาอีเมลสั้นผิดปกติ ({len(body)} ตัวอักษร)")
    for part in (subject, body):
        m = PLACEHOLDER_RE.search(part)
        if m:
            raise ValueError(f"AI ใส่ข้อความเติมคำที่ยังไม่ได้แทนค่า: {m.group(0)}")
    return subject, body


def parse_email_text(text, school_name, is_muni=False):
    """แยกหัวข้อ/เนื้อหาจากข้อความล้วนที่ Gemini ตอบ (สำรองเมื่อไม่ได้เป็น JSON)"""
    text = re.sub(r"^```[a-zA-Z]*\s*|\s*```$", "", text.strip())
    lines = text.splitlines()
    subject = ""
    body_start = 0
    for i, line in enumerate(lines[:5]):
        m = SUBJECT_RE.match(line)
        if m and m.group(1).strip():
            subject = m.group(1).strip()
            body_start = i + 1
            break
    return clean_draft(subject, "\n".join(lines[body_start:]), school_name, is_muni=is_muni)


def extract_draft(text, school_name, is_muni=False):
    """อ่านผลจาก Gemini: ปกติเป็น JSON {"subject","body"} ถ้าไม่ใช่ให้ลองแบบข้อความล้วน"""
    cleaned = re.sub(r"^```[a-zA-Z]*\s*|\s*```$", "", text.strip())
    try:
        data = json.loads(cleaned)
    except json.JSONDecodeError:
        data = None
    if isinstance(data, list) and data and isinstance(data[0], dict):
        data = data[0]
    if isinstance(data, dict) and isinstance(data.get("subject"), str) \
            and isinstance(data.get("body"), str):
        return clean_draft(data["subject"], data["body"], school_name, is_muni=is_muni)
    return parse_email_text(text, school_name, is_muni=is_muni)


# --- ให้ Gemini ร่างอีเมล ---
def generate_email_content(school_name, level, province, target_camp):
    theme = get_monthly_theme(NOW.month)
    is_muni = is_municipality(school_name)

    if is_muni:
        prompt = f"""
คุณคือฝ่ายการตลาดของทีมงาน "Seedling – ต้นกล้าสัมพันธ์" ผู้จัดโครงการค่ายพัฒนาผู้เรียนและกิจกรรมเสริมทักษะสำหรับโรงเรียนในสังกัดเทศบาล (อปท.)
ช่วยเขียนอีเมลภาษาไทยเพื่อเสนอโครงการจัดค่ายให้กับหน่วยงานต่อไปนี้:
- ชื่อหน่วยงาน: {school_name}
- ระดับกลุ่มเป้าหมาย: {level or "นักเรียนโรงเรียนในสังกัด (ปรับได้ตามระดับชั้น)"}
- จังหวัด: {province or "ไม่ระบุ"}
- ค่ายที่เหมาะสม: {target_camp or "ไม่ระบุ (แนะนำทั้ง 4 หมวดหลักสูตร หรือเน้นตามธีมประจำเดือน)"}
- ธีมแนะนำประจำเดือนนี้: {theme}

หลักสูตรค่ายแนะนำ 4 หมวดของทีมงาน:
1. ค่ายความรู้บูรณาการ & ติวเข้มวิชาการ (วิทย์-คณิต, ภาษาอังกฤษ, O-NET แบบ Active Learning)
2. ค่าย AI & Digital Literacy (ทักษะดิจิทัลยุคใหม่ ใช้ AI อย่างสร้างสรรค์ รู้เท่าทันสื่อ)
3. ค่ายคุณธรรม จริยธรรม และทักษะชีวิต (Life Skills)
4. ค่ายผู้นำนักเรียน & นันทนาการสร้างสรรค์ (Student Leadership, Walk Rally)

เงื่อนไข:
1. ภาษาไทยสุภาพ เป็นทางการแบบหนังสือราชการกึ่งประชาสัมพันธ์ กระชับ อ่านจบใน 1 นาที
2. ขึ้นต้นให้เหมาะกับหน่วยงานราชการส่วนท้องถิ่น เช่น "เรียน ท่านนายกเทศมนตรี และผู้อำนวยการ{school_name}" (ปรับคำเรียกให้เป็นธรรมชาติตามชื่อหน่วยงาน ห้ามใช้คำว่า ผู้อำนวยการโรงเรียน)
3. เน้นจุดเด่นที่ตอบโจทย์เทศบาลและโรงเรียนในสังกัด:
   - ออกแบบหลักสูตรตรงตามตัวชี้วัดและยืดหยุ่นตามงบประมาณจริง (1 วัน ไป-กลับ ณ สถานศึกษา หรือ 2 วัน 1 คืน)
   - เอกสารประกอบการจัดซื้อจัดจ้างครบตามระเบียบพัสดุ (เอกสารโครงการ วัตถุประสงค์ ตัวชี้วัด กำหนดการ และใบเสนอราคา) ช่วยลดภาระงานเอกสารเจ้าหน้าที่และคุณครู
   - มีทีมช่างภาพเก็บภาพถ่ายและคลิปวิดีโอสรุปผลโครงการ พร้อมนำไปทำรายงานผลได้ทันที
   - ทีมวิทยากรคนรุ่นใหม่ พลังบวก เข้าถึงง่าย
4. ระบุในเนื้อหาว่าสามารถเปิดดูเอกสารเสนอโครงการและโบรชัวร์ฉบับเต็มได้จากลิงก์ด้านล่าง (ห้ามเขียนว่าแนบไฟล์ PDF)
5. ห้ามแต่งข้อมูลที่ไม่ได้ให้ไว้ เช่น ราคา ผลงานที่ผ่านมา ชื่อหน่วยงานลูกค้าเดิม ตัวเลขสถิติ หรือวันที่
6. เขียนเฉพาะเนื้อหาอีเมลเท่านั้น ห้ามใส่ลิงก์ คำลงท้าย ข้อมูลติดต่อ หรือข้อความสิทธิพิเศษ (ระบบจะเติมให้เอง)
7. ห้ามเว้นช่องให้เติมเอง เช่น [ชื่อผู้รับ] หรือ <ชื่อ>
8. ห้ามใช้ Markdown หรือ HTML ใช้ข้อความธรรมดาที่แบ่งย่อหน้าสวยงาม

ตอบกลับเป็น JSON เท่านั้น มีเฉพาะสองคีย์นี้: {{"subject": "หัวข้ออีเมล 1 บรรทัด", "body": "เนื้อหาอีเมล"}}
"""
    else:
        prompt = f"""
คุณคือฝ่ายการตลาดของทีมงาน "Seedling – ต้นกล้าสัมพันธ์" ผู้จัดค่ายและกิจกรรมพัฒนาผู้เรียนสำหรับโรงเรียน
ช่วยเขียนอีเมลภาษาไทยเพื่อแนะนำโครงการจัดค่ายให้กับโรงเรียนต่อไปนี้:
- ชื่อโรงเรียน: {school_name}
- ระดับชั้น: {level or "ไม่ระบุ (เขียนให้เหมาะกับทุกระดับชั้น)"}
- จังหวัด: {province or "ไม่ระบุ"}
- ค่ายที่เหมาะสม: {target_camp or "ไม่ระบุ (เสนอตามธีมประจำเดือน)"}
- ธีมแนะนำประจำเดือนนี้: {theme}

เงื่อนไข:
1. ภาษาไทยสุภาพ เป็นทางการแต่เป็นมิตร เหมาะกับคุณครูและผู้บริหาร กระชับ อ่านจบใน 1 นาที
2. ขึ้นต้นด้วย "เรียน ท่านผู้อำนวยการและคณะครู{school_name}"
3. เน้นจุดเด่นเหล่านี้: ปรับหลักสูตรและจำนวนฐานได้ตามงบประมาณของโรงเรียน, ลดภาระงานเอกสารของครู,
   มีทีมวิทยากรดูแลความปลอดภัยครบวงจร, พร้อมมอบภาพและวิดีโอไฮไลต์หลังจบค่าย
4. ระบุในเนื้อหาว่าได้แนบ{attachment_note()}มาพร้อมอีเมลฉบับนี้แล้ว
5. ห้ามแต่งข้อมูลที่ไม่ได้ให้ไว้ เช่น ราคา ผลงานที่ผ่านมา ชื่อโรงเรียนลูกค้าเดิม ตัวเลขสถิติ หรือวันที่
6. เขียนเฉพาะเนื้อหาอีเมลเท่านั้น ห้ามใส่คำลงท้าย ข้อมูลติดต่อ หรือข้อความสิทธิพิเศษ (ระบบจะเติมให้เอง)
7. ห้ามเว้นช่องให้เติมเอง เช่น [ชื่อผู้รับ] หรือ <ชื่อ>
8. ห้ามใช้ Markdown หรือ HTML ใช้ข้อความธรรมดาที่แบ่งย่อหน้าสวยงาม

ตอบกลับเป็น JSON เท่านั้น มีเฉพาะสองคีย์นี้: {{"subject": "หัวข้ออีเมล 1 บรรทัด", "body": "เนื้อหาอีเมล"}}
"""

    last = None
    for attempt in range(1, GEMINI_GENERATE_ATTEMPTS + 1):
        text = call_gemini(prompt)
        try:
            subject, body = extract_draft(text, school_name, is_muni=is_muni)
            break
        except ValueError as e:
            last = e
            print(f"[WARN] ร่างอีเมลของ {school_name} ใช้ไม่ได้ (ครั้งที่ {attempt}): {e}")
    else:
        raise ValueError(f"ร่างอีเมลไม่ผ่านหลังลอง {GEMINI_GENERATE_ATTEMPTS} ครั้ง: {last}")

    if is_muni:
        link_block = f"📄 ดูเอกสารเสนอโครงการและโบรชัวร์ฉบับเต็มได้ที่:\n{MUNI_BROCHURE_URL}"
        full_body = f"{body}\n\n{link_block}\n\n{PROMO_TEXT_MUNI}\n\n{SIGNATURE_TEXT}\n\n{UNSUBSCRIBE_TEXT}"
    else:
        full_body = f"{body}\n\n{PROMO_TEXT}\n\n{SIGNATURE_TEXT}\n\n{UNSUBSCRIBE_TEXT}"
    return subject, full_body


# --- ส่งอีเมลผ่าน SMTP ---
def send_email(to_email, subject, body, attach_pdf=True, is_report=False):
    smtp_host = _env("SMTP_HOST")
    smtp_port = int(_env("SMTP_PORT") or "465")
    smtp_user = _env("SMTP_USER")
    smtp_pass = os.environ.get("SMTP_PASS") or ""
    from_addr = sender_address()

    msg = MIMEMultipart()
    msg["From"] = formataddr((SENDER_NAME, from_addr))
    msg["To"] = to_email
    msg["Subject"] = subject
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain=from_addr.split("@")[-1])
    if not is_report:
        msg["Reply-To"] = from_addr
        msg["List-Unsubscribe"] = f"<mailto:{from_addr}?subject=unsubscribe>"
    msg.attach(MIMEText(body, "plain", "utf-8"))

    if attach_pdf:
        pdfs = find_pdfs()
        if not pdfs:
            # ไม่ส่งเมลโรงเรียนที่บอกว่า "แนบไฟล์" แต่ไม่มีไฟล์จริง
            raise FileNotFoundError("ไม่พบไฟล์ .pdf ใน root ของ repo")
        for path in pdfs:
            with open(path, "rb") as f:
                part = MIMEApplication(f.read(), _subtype="pdf")
            part.add_header(
                "Content-Disposition", "attachment",
                filename=("utf-8", "", pdf_display_name(path)),
            )
            msg.attach(part)

    try:
        if smtp_port == 465:
            with smtplib.SMTP_SSL(smtp_host, smtp_port, timeout=SMTP_TIMEOUT) as server:
                server.login(smtp_user, smtp_pass)
                server.send_message(msg, from_addr=from_addr, to_addrs=[to_email])
        else:
            with smtplib.SMTP(smtp_host, smtp_port, timeout=SMTP_TIMEOUT) as server:
                server.starttls()
                server.login(smtp_user, smtp_pass)
                server.send_message(msg, from_addr=from_addr, to_addrs=[to_email])
    except smtplib.SMTPAuthenticationError as e:
        raise FatalSendError(f"ล็อกอิน SMTP ไม่ผ่าน (ตรวจ SMTP_USER/SMTP_PASS): {e}")
    except smtplib.SMTPSenderRefused as e:
        raise FatalSendError(f"เซิร์ฟเวอร์ปฏิเสธผู้ส่ง {from_addr} (อาจโดนจำกัดโควตา): {e}")


# --- การทำงานหลัก ---
def main():
    sent_schools = []
    errors = []
    warnings = []
    stuck = []
    consecutive_failures = 0
    last_send_at = None

    if DRY_RUN:
        print("=== DRY RUN: ไม่ส่งเมลจริง ไม่แก้ชีต ===")
    if TEST_EMAIL:
        print(f"=== TEST MODE: ส่ง 1 ฉบับไปที่ {TEST_EMAIL} เท่านั้น ไม่แก้ชีต ===")
    if REPLIES_ONLY:
        print("=== ตรวจอีเมลตอบกลับอย่างเดียว ===")
    else:
        print(f"ส่งสูงสุด {MAX_EMAILS_PER_RUN} ฉบับ หน่วง {DELAY_SECONDS} วินาที/ฉบับ "
              "เฉพาะแถวที่ Status = Pending (เทศบาล: ลิงก์โบรชัวร์ | โรงเรียน: แนบ PDF เดิม)")
    reply_changes = []

    try:
        check_config()
        sheet = connect_sheets()
        values = sheet.get_all_values()
        if not values:
            raise RuntimeError("ชีต Leads ว่างเปล่า")

        def norm(h):
            return re.sub(r"[\s_]+", "", INVISIBLE_RE.sub("", h)).lower()

        headers = [h.strip() for h in values[0]]
        by_norm = {}
        for i, h in enumerate(headers):
            if h:
                by_norm.setdefault(norm(h), i)
        col = {}
        for name in REQUIRED_COLUMNS + OPTIONAL_COLUMNS:
            if norm(name) in by_norm:
                col[name] = by_norm[norm(name)]
        missing = [c for c in REQUIRED_COLUMNS if c not in col]
        if missing:
            raise RuntimeError(f"ชีต Leads ไม่มีคอลัมน์: {', '.join(missing)} (พบ: {headers})")
        status_col = col["Status"] + 1
        date_col = col["Sent_Date"] + 1
        notes_col = col["Notes"] + 1 if "Notes" in col else None
        if not notes_col and not REPLIES_ONLY:
            warnings.append("ไม่พบคอลัมน์ Notes จึงบันทึกสาเหตุที่ส่งไม่สำเร็จลงชีตไม่ได้")

        rows = []
        for idx, raw in enumerate(values[1:], start=2):
            row = {h: (raw[i].strip() if i < len(raw) else "") for h, i in col.items()}
            row["Email"] = clean_email(row["Email"])
            rows.append((idx, row))

        if not TEST_EMAIL:
            try:
                reply_changes = process_replies(sheet, rows, status_col)
            except SheetWriteError:
                raise
            except Exception as e:
                msg = f"ตรวจอีเมลตอบกลับไม่สำเร็จ: {e}"
                if REPLIES_ONLY:
                    raise RuntimeError(msg)
                warnings.append(msg)
        if REPLIES_ONLY:
            rows = []

        blocked = set()
        for _, row in rows:
            key = row["Email"].lower()
            if key and row["Status"].strip().lower() != "pending":
                blocked.add(key)

        for idx, row in rows:
            if len(sent_schools) >= MAX_EMAILS_PER_RUN:
                break

            if row["Status"].strip().lower() != "pending":
                continue

            email = row["Email"]
            school_name = row["School_Name"]
            key = email.lower()
            notes = row.get("Notes", "")

            if not email or "@" not in email:
                warnings.append(f"แถว {idx} {school_name}: Status เป็น Pending แต่อีเมลว่าง/ไม่สมบูรณ์ ข้ามไป")
                continue
            if key in blocked:
                continue
            if not EMAIL_RE.match(email):
                warnings.append(f"แถว {idx} {school_name}: อีเมลไม่ถูกรูปแบบ ({email})")
                continue
            if not school_name:
                warnings.append(f"แถว {idx}: ไม่มีชื่อหน่วยงาน/โรงเรียน ข้ามไป ({email})")
                continue
            if note_attempts(notes) >= MAX_ROW_ATTEMPTS:
                stuck.append(f"แถว {idx} {school_name} <{email}>: {notes[-120:]}")
                continue
            blocked.add(key)

            is_muni = is_municipality(school_name)

            try:
                subject, body = generate_email_content(
                    school_name,
                    row.get("Level", ""),
                    row.get("Province", ""),
                    row.get("Target_Camp", ""),
                )
                if DRY_RUN:
                    tag = "เทศบาล/อปท. (ลิงก์โบรชัวร์)" if is_muni else "โรงเรียน (แนบ PDF เดิม)"
                    print(f"\n--- [DRY RUN | {tag}] แถว {idx} {school_name} <{email}> ---")
                    print(f"SUBJECT: {subject}\n\n{body}\n")
                    sent_schools.append(f"[DRY RUN] {school_name} ({email})")
                    consecutive_failures = 0
                    continue

                if last_send_at is not None:
                    wait = DELAY_SECONDS - (time.monotonic() - last_send_at)
                    if wait > 0:
                        time.sleep(wait)
                if TEST_EMAIL:
                    subject = f"[ทดสอบ - ร่างสำหรับ {email}] {subject}"
                # เทศบาลส่งเป็นลิงก์ (ไม่แนบ PDF) | โรงเรียนแนบ PDF เดิม
                send_email(TEST_EMAIL or email, subject, body, attach_pdf=(not is_muni))
                last_send_at = time.monotonic()
            except FatalSendError as e:
                errors.append(f"หยุดการทำงาน: {e}")
                print(f"[FATAL] {e}")
                break
            except smtplib.SMTPRecipientsRefused as e:
                last_send_at = time.monotonic()
                warnings.append(
                    f"แถว {idx} {school_name}: เซิร์ฟเวอร์ปฏิเสธอีเมล {email} "
                    f"({e.recipients}) -> ควรตั้ง Status=Invalid"
                )
                write_error_note(sheet, idx, notes_col, notes, f"ปลายทางปฏิเสธอีเมล: {e.recipients}")
                continue
            except Exception as e:
                err_msg = f"แถว {idx} {school_name} ({email}): {type(e).__name__}: {e}"
                errors.append(err_msg)
                print(f"[ERROR] {err_msg}")
                write_error_note(sheet, idx, notes_col, notes, f"{type(e).__name__}: {e}")
                consecutive_failures += 1
                if consecutive_failures >= MAX_CONSECUTIVE_FAILURES:
                    errors.append(
                        f"หยุดการทำงานเพราะพลาดติดต่อกัน {consecutive_failures} ครั้ง "
                        "(ตรวจสอบ SMTP / Gemini / ไฟล์ PDF)"
                    )
                    break
                continue

            consecutive_failures = 0
            sent_schools.append(f"{school_name} ({email})")
            print(f"[OK] Sent to {school_name}" + (f" -> {TEST_EMAIL} (ทดสอบ)" if TEST_EMAIL else ""))
            if TEST_EMAIL:
                try:
                    if send_telegram(
                        f"🧪 [Seedling] ทดสอบระบบ: ส่งเมลทดสอบ (ร่างสำหรับ {school_name}) "
                        f"ไปที่ {TEST_EMAIL} แล้ว\nถ้าเห็นข้อความนี้ แปลว่าแจ้งเตือน Telegram ใช้งานได้ ✅"
                    ):
                        print("[OK] ส่งข้อความทดสอบเข้า Telegram แล้ว")
                except Exception as e:
                    errors.append(f"ส่ง Telegram ไม่สำเร็จ: {e}")
                    print(f"[ERROR] ส่ง Telegram ไม่สำเร็จ: {e}")
                break

            try:
                had_error_note = bool(notes_col) and note_attempts(notes) > 0
                mark_sent(
                    sheet, idx, status_col, date_col,
                    notes_col if had_error_note else None,
                    note_without_error(notes) if had_error_note else None,
                )
            except SheetWriteError as e:
                errors.append(
                    f"ส่งเมลถึง {school_name} ({email}) แล้ว แต่บันทึกลงชีตไม่สำเร็จ: {e} "
                    f"-> กรุณาตั้ง Status=Sent, Sent_Date={TODAY_STR} ที่แถว {idx} ด้วยตนเอง "
                    "และหยุดการทำงานเพื่อกันส่งซ้ำ"
                )
                break

    except Exception as fatal_err:
        errors.append(f"Fatal Error: {fatal_err}")
        print(f"[FATAL] {fatal_err}")

    for w in warnings:
        print(f"[WARN] {w}")
    for s in stuck:
        print(f"[SKIP] พลาดครบ {MAX_ROW_ATTEMPTS} ครั้งแล้ว ข้ามไป: {s}")
    if not sent_schools and not errors and not REPLIES_ONLY:
        print("ไม่มีรายชื่อที่ต้องส่งในรอบนี้ (ไม่มีแถว Pending ที่พร้อมส่ง)")
    if REPLIES_ONLY and not reply_changes and not errors:
        print("ไม่มีเมลตอบกลับใหม่")

    # --- ส่งอีเมลสรุปผล / แจ้งเตือน Error ---
    report_email = clean_email(_env("REPORT_EMAIL"))
    if not DRY_RUN and not TEST_EMAIL and (
        sent_schools or errors or warnings or reply_changes
    ):
        n_replied = sum(1 for c in reply_changes if c["kind"] == "replied")
        if REPLIES_ONLY:
            report_subject = f"[Seedling] อัปเดตเมลตอบกลับ {TODAY_STR}"
            if n_replied:
                report_subject = f"🔔 [Seedling] มีหน่วยงาน/โรงเรียนตอบกลับ {n_replied} แห่ง ({TODAY_STR})"
            if errors:
                report_subject = f"❌ [Seedling] ตรวจเมลตอบกลับไม่สำเร็จ ({TODAY_STR})"
            report_body = f"ผลการตรวจอีเมลตอบกลับวันที่ {TODAY_STR}\n"
        else:
            report_subject = (
                f"[Seedling Report] สรุปการส่งเมลประจำวันที่ {TODAY_STR} "
                f"(สำเร็จ {len(sent_schools)} | พลาด {len(errors)})"
            )
            report_body = f"สรุปผลการส่งอีเมลอัตโนมัติวันที่ {TODAY_STR}\n\n"
            report_body += f"✅ ส่งสำเร็จ ({len(sent_schools)} แห่ง):\n" + (
                "\n".join(f"- {s}" for s in sent_schools) or "- ไม่มี"
            )
        if reply_changes:
            report_body += "\n\n" + format_reply_changes(reply_changes)
        if errors:
            report_body += f"\n\n❌ พบข้อผิดพลาด ({len(errors)} รายการ):\n" + "\n".join(
                f"- {e}" for e in errors
            )
        if warnings:
            report_body += f"\n\n⚠️ ข้อสังเกต ({len(warnings)} รายการ):\n" + "\n".join(
                f"- {w}" for w in warnings
            )
        if stuck:
            report_body += (
                f"\n\n⏸ แถวที่พลาดครบ {MAX_ROW_ATTEMPTS} ครั้งและถูกข้าม ({len(stuck)} แห่ง) "
                "— แก้อีเมลแล้วล้างส่วน ERROR ในคอลัมน์ Notes เพื่อให้ลองส่งใหม่:\n"
                + "\n".join(f"- {s}" for s in stuck)
            )
        if report_email:
            try:
                send_email(report_email, report_subject, report_body, attach_pdf=False, is_report=True)
            except Exception as e:
                errors.append(f"ส่งอีเมลรายงานไม่สำเร็จ: {e}")
                print(f"[ERROR] ส่งอีเมลรายงานไม่สำเร็จ: {e}")
        try:
            if send_telegram(f"{report_subject}\n\n{report_body}"):
                print("[OK] ส่งแจ้งเตือนเข้า Telegram แล้ว")
        except Exception as e:
            errors.append(f"ส่ง Telegram ไม่สำเร็จ: {e}")
            print(f"[ERROR] ส่ง Telegram ไม่สำเร็จ: {e}")

    if errors:
        print(f"\nสรุป: ส่งสำเร็จ {len(sent_schools)} | ข้อผิดพลาด {len(errors)}")
        for e in errors:
            print(f"- {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
