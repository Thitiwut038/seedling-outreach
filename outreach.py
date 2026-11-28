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
CURRENT_MONTH = NOW.strftime("%Y-%m")
TODAY_STR = NOW.strftime("%Y-%m-%d")


def _env_flag(name):
    return (os.environ.get(name) or "").strip().lower() in {"1", "true", "yes", "y"}


# DRY_RUN=true : ร่างอีเมลด้วย Gemini แล้วแสดงผลใน log เท่านั้น
#                ไม่ส่งเมลจริง ไม่แก้ชีต ไม่หน่วงเวลา
DRY_RUN = _env_flag("DRY_RUN")

# TEST_EMAIL=อีเมล : ร่างเมลจริงจากโรงเรียนแถวแรกที่ส่งได้ 1 ฉบับ แต่ส่งไปที่อีเมลนี้แทน
#                    ไม่แก้ชีต ไม่ส่งรายงาน (ใช้ทดสอบว่า SMTP/Gemini/PDF ใช้งานได้)
TEST_EMAIL = (os.environ.get("TEST_EMAIL") or "").strip()
if TEST_EMAIL:
    DRY_RUN = False

# REPLIES_ONLY=true : ตรวจอีเมลตอบกลับอย่างเดียว (รันทุกวัน) ไม่ส่งเมลหาโรงเรียน
REPLIES_ONLY = _env_flag("REPLIES_ONLY")

MAX_EMAILS_PER_RUN = 1 if TEST_EMAIL else int(
    os.environ.get("MAX_EMAILS") or (3 if DRY_RUN else 15)
)
DELAY_SECONDS = 240  # หน่วงเวลา 4 นาทีต่อฉบับ (กัน Spam)
MAX_CONSECUTIVE_FAILURES = 3  # พลาดติดกันกี่ครั้งให้หยุดทั้งหมด (กันบัญชีเมลโดนล็อก)
SMTP_TIMEOUT = 60

PDF_CANDIDATES = ["company_profile.pdf.pdf", "company_profile.pdf"]
PDF_DISPLAY_NAME = "เกี่ยวกับ Seedling - ต้นกล้าสัมพันธ์.pdf"
SENDER_NAME = os.environ.get("SENDER_NAME") or "Seedling - ต้นกล้าสัมพันธ์"

GEMINI_TIMEOUT_MS = 120_000  # กัน Gemini ค้างนานจนงานโดน GitHub ตัดทิ้ง
GEMINI_GENERATE_ATTEMPTS = 3  # ร่างใหม่ได้กี่ครั้งถ้าผลลัพธ์ใช้ไม่ได้

SKIP_STATUSES = {
    "replied", "booked", "unsubscribed",
    "bounced", "invalid", "do not contact", "dnc",
    # สถานะภาษาไทยที่อาจพิมพ์ลงชีตเอง
    "ตอบกลับแล้ว", "จองแล้ว", "ยกเลิก", "ยกเลิกรับข่าวสาร",
    "ห้ามติดต่อ", "อีเมลตีกลับ", "อีเมลผิด",
}
REQUIRED_COLUMNS = ["School_Name", "Email", "Status", "Sent_Date"]
OPTIONAL_COLUMNS = ["Level", "Target_Camp"]
EMAIL_RE = re.compile(r"^[^@\s,;<>]+@[^@\s,;<>]+\.[^@\s,;<>]+$")
# ตัวอักษรล่องหนที่มักติดมาตอนคัดลอกอีเมลจากเว็บ
INVISIBLE_RE = re.compile("[\u200b\u200c\u200d\u2060\ufeff]")
# ข้อความเติมคำที่ AI ชอบใส่ไว้ เช่น [ชื่อผู้รับ], [Your Name], <ชื่อโรงเรียน>
PLACEHOLDER_RE = re.compile(r"\[[^\]\n]{1,40}\]|<[^>\n]{1,40}>|\{[^}\n]{1,40}\}|X{3,}")

# ข้อความส่วนท้ายที่ต้องตรงตัวเสมอ -> ต่อท้ายด้วยโค้ด ไม่ให้ AI เขียนเอง
PROMO_TEXT = (
    "✨ สิทธิพิเศษสำหรับสถานศึกษา: เพียงแจ้งข้อความว่า 'มาจากน้องกาย' "
    "เมื่อติดต่อสอบถามหรือขอใบเสนอราคา รับส่วนลดพิเศษสำหรับโครงการของท่านทันที"
)
SIGNATURE_TEXT = (
    "ขอแสดงความนับถือ\n"
    "ทีมงาน Seedling – ต้นกล้าสัมพันธ์\n"
    "โทร: 082-885-0678 | LINE ID: 0833291216\n"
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


def _env(name):
    return (os.environ.get(name) or "").strip()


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
    """ตัดส่วนที่อ้างอิง (quote) เมลเดิมของเราออก เหลือเฉพาะที่โรงเรียนเขียนเอง
    สำคัญ: เมลเราเองมีคำว่า 'ยกเลิกรับข่าวสาร' อยู่ท้ายเมล ห้ามนับว่าเป็นคำขอยกเลิก"""
    lines = [l for l in text.splitlines() if not l.lstrip().startswith(">")]
    text = "\n".join(lines)
    m = QUOTE_HEADER_RE.search(text)
    if m:
        text = text[: m.start()]
    flat = re.sub(r"\s+", " ", text)
    for own in (UNSUBSCRIBE_TEXT, PROMO_TEXT):
        flat = flat.replace(re.sub(r"\s+", " ", own), " ")
    # ตัดตั้งแต่ลายเซ็นของเราเป็นต้นไป (เมลเดิมที่แนบมาโดยไม่มีเครื่องหมาย quote)
    sig = re.sub(r"\s+", " ", SIGNATURE_TEXT)[:40]
    if sig in flat:
        flat = flat[: flat.index(sig)]
    return flat.strip()


def classify_message(raw, known_emails):
    """คืนค่า list ของ (อีเมลโรงเรียน, ประเภท, หัวข้อ, ข้อความย่อ)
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
        out.append(f"🔔 โรงเรียนตอบกลับ ({len(replied)} แห่ง) — กรุณาตอบกลับด้วยตนเอง:")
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
                   "ควรหาอีเมลใหม่ของโรงเรียนเหล่านี้:")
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
    if not find_pdf():
        problems.append(f"ไม่พบไฟล์ PDF ({', '.join(PDF_CANDIDATES)})")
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


# --- เช็คว่าแถวนี้ส่งไปแล้วในเดือนนี้หรือยัง ---
def sent_this_month(sent_date, month=CURRENT_MONTH):
    """รองรับทั้ง 2026-12-05 และวันที่ที่ Google Sheets แปลงเป็นรูปแบบท้องถิ่น
    (เช่น 5/12/2026, 12/5/2026, ปี พ.ศ.) ถ้าก้ำกึ่งระหว่างวัน/เดือน ให้ถือว่าส่งแล้ว
    เพื่อไม่ให้ส่งซ้ำ"""
    s = str(sent_date).strip()
    if not s:
        return False
    if s.startswith(month):
        return True
    m = re.match(r"^(\d{1,4})[/\-.](\d{1,2})[/\-.](\d{1,4})", s)
    if not m:
        return False
    a, b, c = (int(x) for x in m.groups())
    cur_year, cur_month = int(month[:4]), int(month[5:7])
    if len(m.group(1)) == 4:
        year, months = a, {b}
    else:
        year, months = c, {a, b}
    if year < 100:
        # ปีย่อ 2 หลัก อาจเป็น ค.ศ. (26 -> 2026) หรือ พ.ศ. (69 -> 2569 -> 2026)
        years = {2000 + year, 2500 + year - 543}
    elif year > 2400:
        years = {year - 543}
    else:
        years = {year}
    return cur_year in years and cur_month in months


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


def mark_sent(sheet, row_idx, status_col, date_col):
    """อัปเดต Status + Sent_Date ในคำสั่งเดียว เขียนแบบ RAW (เก็บเป็นข้อความ
    ไม่ให้ Sheets แปลงเป็นวันที่) และลองซ้ำเมื่อพลาด"""
    updates = [
        {"range": rowcol_to_a1(row_idx, status_col), "values": [["Sent"]]},
        {"range": rowcol_to_a1(row_idx, date_col), "values": [[TODAY_STR]]},
    ]
    last = None
    for attempt in range(1, 4):
        try:
            sheet.batch_update(updates, value_input_option="RAW")
            return
        except Exception as e:
            last = e
            time.sleep(5 * attempt)
    raise SheetWriteError(str(last))


# --- Gemini ---
def _model_candidates():
    primary = _env("GEMINI_MODEL") or "gemini-3.5-flash"
    out = []
    for m in (primary, "gemini-3.5-flash", "gemini-2.5-flash"):
        if m not in out:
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
    client = _client()
    last = None
    for model in _model_candidates():
        for attempt in range(1, 4):
            try:
                response = client.models.generate_content(model=model, contents=prompt)
                text = (response.text or "").strip()
                if not text:
                    raise ValueError("Gemini ตอบกลับว่างเปล่า")
                return text
            except Exception as e:
                last = e
                msg = str(e)
                if "404" in msg or "NOT_FOUND" in msg or "no longer available" in msg:
                    print(f"[WARN] โมเดล {model} ใช้ไม่ได้ ลองตัวถัดไป: {e}")
                    break
                if "API_KEY_INVALID" in msg or "PERMISSION_DENIED" in msg or "401" in msg:
                    # คีย์ผิด ลองซ้ำก็ไม่ผ่าน
                    raise FatalSendError(f"GEMINI_API_KEY ใช้ไม่ได้: {e}")
                if attempt < 3:
                    time.sleep(10 * attempt)
    raise RuntimeError(f"เรียก Gemini ไม่สำเร็จ: {last}")


SUBJECT_RE = re.compile(
    r"^[\s#>*_`\-]*(?:SUBJECT|หัวข้อ(?:อีเมล)?)\s*[*_]*\s*[:：]\s*[*_]*\s*(.+?)[\s*_]*$",
    re.IGNORECASE,
)


def parse_email_text(text, school_name):
    """แยกหัวข้อ/เนื้อหาจากข้อความที่ Gemini ตอบ (ทนต่อ markdown และคำนำหน้า)"""
    text = re.sub(r"^```[a-zA-Z]*\s*|\s*```$", "", text.strip())
    lines = text.splitlines()
    subject = f"เสนอโครงการจัดค่ายและกิจกรรมพัฒนาผู้เรียนสำหรับ {school_name}"
    body_start = 0
    for i, line in enumerate(lines[:5]):
        m = SUBJECT_RE.match(line)
        if m and m.group(1).strip():
            subject = m.group(1).strip()
            body_start = i + 1
            break
    body = re.sub(r"\*\*|__", "", "\n".join(lines[body_start:])).strip()

    # ถ้าโมเดลเขียนส่วนท้ายมาเอง ให้ตัดทิ้ง (โค้ดจะต่อท้ายให้เอง)
    for marker in ("ขอแสดงความนับถือ", "ด้วยความเคารพ", "สิทธิพิเศษสำหรับสถานศึกษา"):
        idx = body.find(marker)
        if idx != -1:
            body = body[:idx]
    body = body.rstrip(" ✨\n-—_*")
    body = re.sub(r"\n{3,}", "\n\n", body)

    subject = re.sub(r"\s+", " ", subject).strip(" \"'“”")[:150]
    if len(body) < 80:
        raise ValueError(f"เนื้อหาอีเมลสั้นผิดปกติ ({len(body)} ตัวอักษร)")
    for part in (subject, body):
        m = PLACEHOLDER_RE.search(part)
        if m:
            raise ValueError(f"AI ใส่ข้อความเติมคำที่ยังไม่ได้แทนค่า: {m.group(0)}")
    return subject, body


# --- ให้ Gemini ร่างอีเมล ---
def generate_email_content(school_name, level, target_camp):
    theme = get_monthly_theme(NOW.month)

    prompt = f"""
คุณคือฝ่ายการตลาดของทีมงาน "Seedling – ต้นกล้าสัมพันธ์"
ช่วยเขียนอีเมลภาษาไทยแบบสุภาพ เป็นมืออาชีพ และกระชับ เพื่อแนะนำโครงการจัดค่ายและกิจกรรมให้กับโรงเรียนต่อไปนี้:
- ชื่อโรงเรียน: {school_name}
- ระดับชั้น: {level or "ไม่ระบุ (เขียนให้เหมาะกับทุกระดับชั้น)"}
- ค่ายที่เหมาะสม: {target_camp or "ไม่ระบุ (เสนอตามธีมประจำเดือน)"}
- ธีมแนะนำประจำเดือนนี้: {theme}

เงื่อนไข:
1. บรรทัดแรกให้ขึ้นต้นด้วย "SUBJECT: " ตามด้วยหัวข้ออีเมลที่น่าสนใจ (ไม่เกิน 1 บรรทัด)
2. เว้น 1 บรรทัด แล้วตามด้วยเนื้อหาอีเมล (ไม่ต้องใส่ HTML และไม่ใช้ Markdown เช่น ** หรือ #, ใช้ข้อความธรรมดาที่จัดย่อหน้าสวยงาม)
3. แจ้งในเนื้อหาว่ามีแนบไฟล์ Company Profile PDF มาให้พิจารณาด้วย
4. ห้ามแต่งข้อมูลที่ไม่ได้ให้ไว้ เช่น ราคา ผลงานที่ผ่านมา ชื่อโรงเรียนลูกค้าเดิม ตัวเลขสถิติ หรือวันที่
5. เขียนเฉพาะหัวข้อและเนื้อหาเท่านั้น ห้ามใส่คำลงท้าย ข้อมูลติดต่อ หรือข้อความสิทธิพิเศษ (ระบบจะเติมให้เอง)
6. ห้ามเว้นช่องให้เติมเอง เช่น [ชื่อผู้รับ] หรือ <ชื่อ> ให้ขึ้นต้นด้วย "เรียน ท่านผู้อำนวยการและคณะครู{school_name}"
"""
    last = None
    for attempt in range(1, GEMINI_GENERATE_ATTEMPTS + 1):
        text = call_gemini(prompt)
        try:
            subject, body = parse_email_text(text, school_name)
            break
        except ValueError as e:
            last = e
            print(f"[WARN] ร่างอีเมลของ {school_name} ใช้ไม่ได้ (ครั้งที่ {attempt}): {e}")
    else:
        raise ValueError(f"ร่างอีเมลไม่ผ่านหลังลอง {GEMINI_GENERATE_ATTEMPTS} ครั้ง: {last}")
    full_body = f"{body}\n\n{PROMO_TEXT}\n\n{SIGNATURE_TEXT}\n\n{UNSUBSCRIBE_TEXT}"
    return subject, full_body


def find_pdf():
    for p in PDF_CANDIDATES:
        if os.path.exists(p):
            return p
    return None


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
        pdf_path = find_pdf()
        if not pdf_path:
            # ไม่ส่งเมลที่บอกว่า "แนบไฟล์" แต่ไม่มีไฟล์จริง
            raise FileNotFoundError(f"ไม่พบไฟล์ PDF ({', '.join(PDF_CANDIDATES)})")
        with open(pdf_path, "rb") as f:
            part = MIMEApplication(f.read(), _subtype="pdf")
        part.add_header(
            "Content-Disposition", "attachment", filename=("utf-8", "", PDF_DISPLAY_NAME)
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
        # รหัสผ่านผิด: ลองต่อจะโดนล็อกบัญชี -> หยุดทั้งหมด
        raise FatalSendError(f"ล็อกอิน SMTP ไม่ผ่าน (ตรวจ SMTP_USER/SMTP_PASS): {e}")
    except smtplib.SMTPSenderRefused as e:
        raise FatalSendError(f"เซิร์ฟเวอร์ปฏิเสธผู้ส่ง {from_addr} (อาจโดนจำกัดโควตา): {e}")


# --- การทำงานหลัก ---
def main():
    sent_schools = []
    errors = []
    warnings = []
    consecutive_failures = 0
    last_send_at = None

    if DRY_RUN:
        print("=== DRY RUN: ไม่ส่งเมลจริง ไม่แก้ชีต ===")
    if TEST_EMAIL:
        print(f"=== TEST MODE: ส่ง 1 ฉบับไปที่ {TEST_EMAIL} เท่านั้น ไม่แก้ชีต ===")
    if REPLIES_ONLY:
        print("=== ตรวจอีเมลตอบกลับอย่างเดียว ===")
    reply_changes = []

    try:
        check_config()
        sheet = connect_sheets()
        values = sheet.get_all_values()
        if not values:
            raise RuntimeError("ชีต Leads ว่างเปล่า")

        # จับคู่หัวคอลัมน์แบบไม่สนตัวพิมพ์เล็ก/ใหญ่และช่องว่าง (เช่น "email", "Sent Date")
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

        rows = []
        for idx, raw in enumerate(values[1:], start=2):
            row = {h: (raw[i].strip() if i < len(raw) else "") for h, i in col.items()}
            row["Email"] = clean_email(row["Email"])
            rows.append((idx, row))

        # ตรวจเมลตอบกลับก่อนส่ง จะได้ไม่ส่งหาโรงเรียนที่เพิ่งขอยกเลิก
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

        # อีเมลที่ห้ามส่ง: ส่งไปแล้วเดือนนี้ หรือมีแถวไหนตั้งสถานะห้ามส่งไว้
        # (กันกรณีโรงเรียนเดียวกันอยู่หลายแถว)
        blocked = set()
        for _, row in rows:
            key = row["Email"].lower()
            if key and (
                row["Status"].lower() in SKIP_STATUSES or sent_this_month(row["Sent_Date"])
            ):
                blocked.add(key)

        for idx, row in rows:
            if len(sent_schools) >= MAX_EMAILS_PER_RUN:
                break

            email = row["Email"]
            school_name = row["School_Name"]
            key = email.lower()

            # ข้ามถ้าไม่มีเมล, สถานะไม่ให้ส่ง, ส่งไปแล้วในเดือนนี้ หรือเพิ่งส่งในรอบนี้
            if not email or key in blocked:
                continue
            if not EMAIL_RE.match(email):
                warnings.append(f"แถว {idx} {school_name}: อีเมลไม่ถูกรูปแบบ ({email})")
                continue
            if not school_name:
                warnings.append(f"แถว {idx}: ไม่มีชื่อโรงเรียน ข้ามไป ({email})")
                continue
            blocked.add(key)

            try:
                subject, body = generate_email_content(
                    school_name, row.get("Level", ""), row.get("Target_Camp", "")
                )
                if DRY_RUN:
                    print(f"\n--- [DRY RUN] แถว {idx} {school_name} <{email}> ---")
                    print(f"SUBJECT: {subject}\n\n{body}\n")
                    sent_schools.append(f"[DRY RUN] {school_name} ({email})")
                    consecutive_failures = 0
                    continue

                # หน่วงเวลาระหว่างฉบับ (นับจากฉบับก่อนหน้า ไม่ต้องรอหลังฉบับสุดท้าย)
                if last_send_at is not None:
                    wait = DELAY_SECONDS - (time.monotonic() - last_send_at)
                    if wait > 0:
                        time.sleep(wait)
                if TEST_EMAIL:
                    subject = f"[ทดสอบ - ร่างสำหรับ {email}] {subject}"
                send_email(TEST_EMAIL or email, subject, body, attach_pdf=True)
                last_send_at = time.monotonic()
            except FatalSendError as e:
                errors.append(f"หยุดการทำงาน: {e}")
                print(f"[FATAL] {e}")
                break
            except smtplib.SMTPRecipientsRefused as e:
                # ปัญหาที่อีเมลปลายทางเอง ไม่ใช่ระบบ -> ไม่นับเป็นพลาดติดกัน
                last_send_at = time.monotonic()
                warnings.append(
                    f"แถว {idx} {school_name}: เซิร์ฟเวอร์ปฏิเสธอีเมล {email} "
                    f"({e.recipients}) -> ควรตั้ง Status=Invalid"
                )
                continue
            except Exception as e:
                err_msg = f"แถว {idx} {school_name} ({email}): {type(e).__name__}: {e}"
                errors.append(err_msg)
                print(f"[ERROR] {err_msg}")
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
                mark_sent(sheet, idx, status_col, date_col)
            except SheetWriteError as e:
                # ส่งไปแล้วแต่บันทึกไม่ได้ -> หยุดทันที ไม่ให้ส่งซ้ำ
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
    if not sent_schools and not errors and not REPLIES_ONLY:
        print("ไม่มีรายชื่อที่ต้องส่งในรอบนี้")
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
                report_subject = f"🔔 [Seedling] มีโรงเรียนตอบกลับ {n_replied} แห่ง ({TODAY_STR})"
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

    # ให้ GitHub Actions แสดงสีแดงเมื่อมีข้อผิดพลาด (จะได้ไม่พังเงียบ)
    if errors:
        print(f"\nสรุป: ส่งสำเร็จ {len(sent_schools)} | ข้อผิดพลาด {len(errors)}")
        for e in errors:
            print(f"- {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
