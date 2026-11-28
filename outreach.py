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

MAX_EMAILS_PER_RUN = int(os.environ.get("MAX_EMAILS") or (3 if DRY_RUN else 15))
DELAY_SECONDS = 240  # หน่วงเวลา 4 นาทีต่อฉบับ (กัน Spam)
MAX_CONSECUTIVE_FAILURES = 3  # พลาดติดกันกี่ครั้งให้หยุดทั้งหมด (กันบัญชีเมลโดนล็อก)
SMTP_TIMEOUT = 60

PDF_CANDIDATES = ["company_profile.pdf.pdf", "company_profile.pdf"]
PDF_DISPLAY_NAME = "เกี่ยวกับ Seedling - ต้นกล้าสัมพันธ์.pdf"
SENDER_NAME = os.environ.get("SENDER_NAME") or "Seedling - ต้นกล้าสัมพันธ์"

SKIP_STATUSES = {
    "replied", "booked", "unsubscribed",
    "bounced", "invalid", "do not contact", "dnc",
}
REQUIRED_COLUMNS = ["School_Name", "Email", "Status", "Sent_Date"]
EMAIL_RE = re.compile(r"^[^@\s,;<>]+@[^@\s,;<>]+\.[^@\s,;<>]+$")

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
        year += 2000
    if year > 2400:
        year -= 543
    return year == cur_year and cur_month in months


# --- เชื่อมต่อ Google Sheets ---
def connect_sheets():
    creds_dict = json.loads(os.environ["GOOGLE_CREDENTIALS_JSON"])
    scopes = ["https://www.googleapis.com/auth/spreadsheets"]
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    client = gspread.authorize(creds)
    sheet = client.open_by_key(os.environ["SPREADSHEET_ID"]).worksheet("Leads")
    return sheet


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
    primary = (os.environ.get("GEMINI_MODEL") or "").strip() or "gemini-3.5-flash"
    out = []
    for m in (primary, "gemini-3.5-flash", "gemini-2.5-flash"):
        if m not in out:
            out.append(m)
    return out


def call_gemini(prompt):
    client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])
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
    for marker in ("ขอแสดงความนับถือ", "สิทธิพิเศษสำหรับสถานศึกษา"):
        idx = body.find(marker)
        if idx != -1:
            body = body[:idx]
    body = body.rstrip(" ✨\n-—_*")

    subject = re.sub(r"\s+", " ", subject)[:150]
    if len(body) < 80:
        raise ValueError(f"เนื้อหาอีเมลสั้นผิดปกติ ({len(body)} ตัวอักษร)")
    return subject, body


# --- ให้ Gemini ร่างอีเมล ---
def generate_email_content(school_name, level, target_camp):
    theme = get_monthly_theme(NOW.month)

    prompt = f"""
คุณคือฝ่ายการตลาดของทีมงาน "Seedling – ต้นกล้าสัมพันธ์"
ช่วยเขียนอีเมลภาษาไทยแบบสุภาพ เป็นมืออาชีพ และกระชับ เพื่อแนะนำโครงการจัดค่ายและกิจกรรมให้กับโรงเรียนต่อไปนี้:
- ชื่อโรงเรียน: {school_name}
- ระดับชั้น: {level}
- ค่ายที่เหมาะสม: {target_camp}
- ธีมแนะนำประจำเดือนนี้: {theme}

เงื่อนไข:
1. บรรทัดแรกให้ขึ้นต้นด้วย "SUBJECT: " ตามด้วยหัวข้ออีเมลที่น่าสนใจ (ไม่เกิน 1 บรรทัด)
2. เว้น 1 บรรทัด แล้วตามด้วยเนื้อหาอีเมล (ไม่ต้องใส่ HTML และไม่ใช้ Markdown เช่น ** หรือ #, ใช้ข้อความธรรมดาที่จัดย่อหน้าสวยงาม)
3. แจ้งในเนื้อหาว่ามีแนบไฟล์ Company Profile PDF มาให้พิจารณาด้วย
4. ห้ามแต่งข้อมูลที่ไม่ได้ให้ไว้ เช่น ราคา ผลงานที่ผ่านมา ชื่อโรงเรียนลูกค้าเดิม ตัวเลขสถิติ หรือวันที่
5. เขียนเฉพาะหัวข้อและเนื้อหาเท่านั้น ห้ามใส่คำลงท้าย ข้อมูลติดต่อ หรือข้อความสิทธิพิเศษ (ระบบจะเติมให้เอง)
"""
    text = call_gemini(prompt)
    subject, body = parse_email_text(text, school_name)
    full_body = f"{body}\n\n{PROMO_TEXT}\n\n{SIGNATURE_TEXT}\n\n{UNSUBSCRIBE_TEXT}"
    return subject, full_body


def find_pdf():
    for p in PDF_CANDIDATES:
        if os.path.exists(p):
            return p
    return None


# --- ส่งอีเมลผ่าน SMTP ---
def send_email(to_email, subject, body, attach_pdf=True, is_report=False):
    smtp_host = os.environ["SMTP_HOST"]
    smtp_port = int(os.environ.get("SMTP_PORT") or "465")
    smtp_user = os.environ["SMTP_USER"]
    smtp_pass = os.environ["SMTP_PASS"]

    msg = MIMEMultipart()
    msg["From"] = formataddr((SENDER_NAME, smtp_user))
    msg["To"] = to_email
    msg["Subject"] = subject
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain=smtp_user.split("@")[-1])
    if not is_report:
        msg["List-Unsubscribe"] = f"<mailto:{smtp_user}?subject=unsubscribe>"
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

    if smtp_port == 465:
        with smtplib.SMTP_SSL(smtp_host, smtp_port, timeout=SMTP_TIMEOUT) as server:
            server.login(smtp_user, smtp_pass)
            server.send_message(msg)
    else:
        with smtplib.SMTP(smtp_host, smtp_port, timeout=SMTP_TIMEOUT) as server:
            server.starttls()
            server.login(smtp_user, smtp_pass)
            server.send_message(msg)


# --- การทำงานหลัก ---
def main():
    sent_schools = []
    errors = []
    warnings = []
    consecutive_failures = 0

    if DRY_RUN:
        print("=== DRY RUN: ไม่ส่งเมลจริง ไม่แก้ชีต ===")

    try:
        sheet = connect_sheets()
        values = sheet.get_all_values()
        if not values:
            raise RuntimeError("ชีต Leads ว่างเปล่า")

        headers = [h.strip() for h in values[0]]
        col = {}
        for i, h in enumerate(headers):
            if h:
                col.setdefault(h, i)
        missing = [c for c in REQUIRED_COLUMNS if c not in col]
        if missing:
            raise RuntimeError(f"ชีต Leads ไม่มีคอลัมน์: {', '.join(missing)} (พบ: {headers})")
        status_col = col["Status"] + 1
        date_col = col["Sent_Date"] + 1

        for idx, raw in enumerate(values[1:], start=2):
            if len(sent_schools) >= MAX_EMAILS_PER_RUN:
                break

            row = {h: (raw[i].strip() if i < len(raw) else "") for h, i in col.items()}
            email = row.get("Email", "")
            status = row.get("Status", "").lower()
            sent_date = row.get("Sent_Date", "")
            school_name = row.get("School_Name", "")

            # ข้ามถ้าไม่มีเมล, สถานะไม่ให้ส่ง, หรือส่งไปแล้วในเดือนนี้
            if not email or status in SKIP_STATUSES or sent_this_month(sent_date):
                continue
            if not EMAIL_RE.match(email):
                warnings.append(f"แถว {idx} {school_name}: อีเมลไม่ถูกรูปแบบ ({email})")
                continue

            try:
                subject, body = generate_email_content(
                    school_name, row.get("Level", ""), row.get("Target_Camp", "")
                )
                if DRY_RUN:
                    print(f"\n--- [DRY RUN] {school_name} <{email}> ---")
                    print(f"SUBJECT: {subject}\n\n{body}\n")
                    sent_schools.append(f"[DRY RUN] {school_name} ({email})")
                    consecutive_failures = 0
                    continue
                send_email(email, subject, body, attach_pdf=True)
            except Exception as e:
                err_msg = f"{school_name} ({email}): {e}"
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
            print(f"[OK] Sent to {school_name}")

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

            # หน่วงเวลาก่อนส่งฉบับถัดไป
            if len(sent_schools) < MAX_EMAILS_PER_RUN:
                time.sleep(DELAY_SECONDS)

    except Exception as fatal_err:
        errors.append(f"Fatal Error: {fatal_err}")
        print(f"[FATAL] {fatal_err}")

    for w in warnings:
        print(f"[WARN] {w}")
    if not sent_schools and not errors:
        print("ไม่มีรายชื่อที่ต้องส่งในรอบนี้")

    # --- ส่งอีเมลสรุปผล / แจ้งเตือน Error ---
    report_email = (os.environ.get("REPORT_EMAIL") or "").strip()
    if report_email and not DRY_RUN and (sent_schools or errors or warnings):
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
