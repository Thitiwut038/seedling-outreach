import os
import json
import time
import smtplib
from datetime import datetime, timezone, timedelta
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
import gspread
from google.oauth2.service_account import Credentials
from google import genai

# --- ตั้งค่าพื้นฐาน ---
TH_TZ = timezone(timedelta(hours=7))
NOW = datetime.now(TH_TZ)
CURRENT_MONTH = NOW.strftime("%Y-%m")
TODAY_STR = NOW.strftime("%Y-%m-%d")

MAX_EMAILS_PER_RUN = 15
DELAY_SECONDS = 240  # หน่วงเวลา 4 นาทีต่อฉบับ (กัน Spam)
PDF_PATH = "company_profile.pdf.pdf"
PDF_DISPLAY_NAME = "เกี่ยวกับ Seedling - ต้นกล้าสัมพันธ์.pdf"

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
    creds_dict = json.loads(os.environ["GOOGLE_CREDENTIALS_JSON"])
    scopes = ["https://www.googleapis.com/auth/spreadsheets"]
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    client = gspread.authorize(creds)
    sheet = client.open_by_key(os.environ["SPREADSHEET_ID"]).worksheet("Leads")
    return sheet

# --- ให้ Gemini ร่างอีเมล ---
def generate_email_content(school_name, level, target_camp):
    client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])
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
2. เว้น 1 บรรทัด แล้วตามด้วยเนื้อหาอีเมล (ไม่ต้องใส่ HTML, ใช้ข้อความธรรมดาที่จัดย่อหน้าสวยงาม)
3. แจ้งว่ามีแนบไฟล์ Company Profile PDF มาให้พิจารณาด้วย
4. ต้องมีข้อความสิทธิพิเศษนี้ท้ายเนื้อหา:
   "✨ สิทธิพิเศษสำหรับสถานศึกษา: เพียงแจ้งข้อความว่า 'มาจากน้องกาย' เมื่อติดต่อสอบถามหรือขอใบเสนอราคา รับส่วนลดพิเศษสำหรับโครงการของท่านทันที"
5. ลงท้ายด้วยข้อมูลติดต่อนี้เท่านั้น:
   ขอแสดงความนับถือ
   ทีมงาน Seedling – ต้นกล้าสัมพันธ์
   โทร: 082-885-0678 | LINE ID: 0833291216
   Facebook: Seedling-ต้นกล้าสัมพันธ์ | TikTok: seedling_ต้นกล้ากลุ่มสัมพันธ์
   เว็บไซต์: https://seedling-th.com/
"""
    response = client.models.generate_content(
        model="gemini-2.5-flash",
        contents=prompt
    )
    text = response.text.strip()
    lines = text.splitlines()
    subject = f"เสนอโครงการจัดค่ายและกิจกรรมพัฒนาผู้เรียนสำหรับ {school_name}"
    body = text

    if lines and lines[0].upper().startswith("SUBJECT:"):
        subject = lines[0].split(":", 1)[1].strip()
        body = "\n".join(lines[1:]).strip()

    return subject, body

# --- ส่งอีเมลผ่าน SMTP ---
def send_email(to_email, subject, body, attach_pdf=True):
    smtp_host = os.environ["SMTP_HOST"]
    smtp_port = int(os.environ.get("SMTP_PORT", "465"))
    smtp_user = os.environ["SMTP_USER"]
    smtp_pass = os.environ["SMTP_PASS"]

    msg = MIMEMultipart()
    msg["From"] = f"Seedling - ต้นกล้าสัมพันธ์ <{smtp_user}>"
    msg["To"] = to_email
    msg["Subject"] = subject
    msg.attach(MIMEText(body, "plain", "utf-8"))

    if attach_pdf and os.path.exists(PDF_PATH):
        with open(PDF_PATH, "rb") as f:
            part = MIMEApplication(f.read(), Name=PDF_DISPLAY_NAME)
            part["Content-Disposition"] = f'attachment; filename="{PDF_DISPLAY_NAME}"'
            msg.attach(part)

    if smtp_port == 465:
        with smtplib.SMTP_SSL(smtp_host, smtp_port) as server:
            server.login(smtp_user, smtp_pass)
            server.send_message(msg)
    else:
        with smtplib.SMTP(smtp_host, smtp_port) as server:
            server.starttls()
            server.login(smtp_user, smtp_pass)
            server.send_message(msg)

# --- การทำงานหลัก ---
def main():
    sent_schools = []
    errors = []

    try:
        sheet = connect_sheets()
        records = sheet.get_all_records()

        # หาตำแหน่งคอลัมน์ Status และ Sent_Date
        headers = sheet.row_values(1)
        status_col = headers.index("Status") + 1
        date_col = headers.index("Sent_Date") + 1

        skip_statuses = {"replied", "booked", "unsubscribed"}

        for idx, row in enumerate(records, start=2):
            if len(sent_schools) >= MAX_EMAILS_PER_RUN:
                break

            email = str(row.get("Email", "")).strip()
            status = str(row.get("Status", "")).strip().lower()
            sent_date = str(row.get("Sent_Date", "")).strip()
            school_name = str(row.get("School_Name", "")).strip()

            # ข้ามถ้าไม่มีเมล, สถานะไม่ให้ส่ง, หรือส่งไปแล้วในเดือนนี้
            if not email or status in skip_statuses or sent_date.startswith(CURRENT_MONTH):
                continue

            try:
                subject, body = generate_email_content(
                    school_name,
                    row.get("Level", ""),
                    row.get("Target_Camp", "")
                )
                send_email(email, subject, body, attach_pdf=True)

                # อัปเดต Google Sheets
                sheet.update_cell(idx, status_col, "Sent")
                sheet.update_cell(idx, date_col, TODAY_STR)
                sent_schools.append(f"{school_name} ({email})")
                print(f"[OK] Sent to {school_name}")

                # หน่วงเวลาก่อนส่งฉบับถัดไป
                if len(sent_schools) < MAX_EMAILS_PER_RUN:
                    time.sleep(DELAY_SECONDS)

            except Exception as e:
                err_msg = f"{school_name} ({email}): {e}"
                errors.append(err_msg)
                print(f"[ERROR] {err_msg}")

    except Exception as fatal_err:
        errors.append(f"Fatal Error: {fatal_err}")

    # --- ส่งอีเมลสรุปผล / แจ้งเตือน Error ---
    report_email = os.environ.get("REPORT_EMAIL")
    if report_email and (sent_schools or errors):
        report_subject = f"[Seedling Report] สรุปการส่งเมลประจำวันที่ {TODAY_STR} (สำเร็จ {len(sent_schools)} | พลาด {len(errors)})"
        report_body = f"สรุปผลการส่งอีเมลอัตโนมัติวันที่ {TODAY_STR}\n\n"
        report_body += f"✅ ส่งสำเร็จ ({len(sent_schools)} แห่ง):\n" + ("\n".join(f"- {s}" for s in sent_schools) or "- ไม่มี")
        if errors:
            report_body += f"\n\n❌ พบข้อผิดพลาด ({len(errors)} รายการ):\n" + "\n".join(f"- {e}" for e in errors)
        send_email(report_email, report_subject, report_body, attach_pdf=False)

if __name__ == "__main__":
    main()
