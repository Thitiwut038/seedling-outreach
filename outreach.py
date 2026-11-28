import os
import re
import sys
import json
import time
import smtplib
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
    if not sent_schools and not errors:
        print("ไม่มีรายชื่อที่ต้องส่งในรอบนี้")

    # --- ส่งอีเมลสรุปผล / แจ้งเตือน Error ---
    report_email = clean_email(_env("REPORT_EMAIL"))
    if report_email and not DRY_RUN and not TEST_EMAIL and (sent_schools or errors or warnings):
        report_subject = (
            f"[Seedling Report] สรุปการส่งเมลประจำวันที่ {TODAY_STR} "
            f"(สำเร็จ {len(sent_schools)} | พลาด {len(errors)})"
        )
        report_body = f"สรุปผลการส่งอีเมลอัตโนมัติวันที่ {TODAY_STR}\n\n"
        report_body += f"✅ ส่งสำเร็จ ({len(sent_schools)} แห่ง):\n" + (
            "\n".join(f"- {s}" for s in sent_schools) or "- ไม่มี"
        )
        if errors:
            report_body += f"\n\n❌ พบข้อผิดพลาด ({len(errors)} รายการ):\n" + "\n".join(
                f"- {e}" for e in errors
            )
        if warnings:
            report_body += f"\n\n⚠️ ข้อสังเกต ({len(warnings)} รายการ):\n" + "\n".join(
                f"- {w}" for w in warnings
            )
        try:
            send_email(report_email, report_subject, report_body, attach_pdf=False, is_report=True)
        except Exception as e:
            errors.append(f"ส่งอีเมลรายงานไม่สำเร็จ: {e}")
            print(f"[ERROR] ส่งอีเมลรายงานไม่สำเร็จ: {e}")

    # ให้ GitHub Actions แสดงสีแดงเมื่อมีข้อผิดพลาด (จะได้ไม่พังเงียบ)
    if errors:
        print(f"\nสรุป: ส่งสำเร็จ {len(sent_schools)} | ข้อผิดพลาด {len(errors)}")
        for e in errors:
            print(f"- {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
