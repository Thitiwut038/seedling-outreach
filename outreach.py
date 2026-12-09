
name: Seedling Daily Outreach

on:
  # --- ปิดตารางเวลาอัตโนมัติไว้ชั่วคราว (ช่วงทดสอบ) ---
  # ตอนพร้อมใช้งานจริง ให้ลบเครื่องหมาย # ด้านล่างออกทั้งหมด
  # schedule:
  #   # ส่งเมลหาโรงเรียน: วันจันทร์–ศุกร์ เวลา 09:00 น. (เวลาไทย = 02:00 UTC)
  #   - cron: '0 2 * * 1-5'
  #   # ตรวจอีเมลตอบกลับ: ทุกวัน เวลา 10:17 น. (เวลาไทย = 03:17 UTC) รวมเสาร์-อาทิตย์
  #   - cron: '17 3 * * *'
  workflow_dispatch: # กดรันเองได้ในหน้าเว็บ GitHub (ค่าเริ่มต้น = โหมดทดลอง ไม่ส่งเมลจริง)
    inputs:
      dry_run:
        description: 'โหมดทดลอง: ร่างอีเมลแล้วแสดงใน log เท่านั้น (ไม่ส่งจริง ไม่แก้ชีต) — เอาติ๊กออกถ้าต้องการส่งจริง'
        type: boolean
        default: true
      test_email:
        description: 'ส่งเมลทดสอบ 1 ฉบับไปที่อีเมลนี้แทนโรงเรียน (ไม่แก้ชีต) — เว้นว่างถ้าไม่ใช้'
        type: string
        default: ''
      replies_only:
        description: 'ตรวจอีเมลตอบกลับอย่างเดียว (ไม่ส่งเมลหาโรงเรียน)'
        type: boolean
        default: false

permissions:
  contents: read
  actions: write # ใช้กันไม่ให้ GitHub ปิดรอบอัตโนมัติเมื่อ repo ไม่มีความเคลื่อนไหว 60 วัน

# กันรันซ้อนกัน (เช่น กดรันเองระหว่างรอบอัตโนมัติ) ซึ่งจะทำให้ส่งเมลซ้ำ
concurrency:
  group: seedling-outreach
  cancel-in-progress: false

jobs:
  run-outreach:
    runs-on: ubuntu-latest
    timeout-minutes: 120
    steps:
      - name: Checkout code
        uses: actions/checkout@v5

      - name: Set up Python
        uses: actions/setup-python@v6
        with:
          python-version: '3.11'
          cache: 'pip'

      - name: Install dependencies
        run: pip install -r requirements.txt

      - name: Run outreach script
        id: outreach
        env:
          # รอบอัตโนมัติ (schedule) = ส่งจริงเสมอ / กดรันเอง = ตามตัวเลือก dry_run
          DRY_RUN: ${{ github.event_name == 'workflow_dispatch' && inputs.dry_run && 'true' || 'false' }}
          TEST_EMAIL: ${{ github.event_name == 'workflow_dispatch' && inputs.test_email || '' }}
          REPLIES_ONLY: ${{ (github.event.schedule == '17 3 * * *' || (github.event_name == 'workflow_dispatch' && inputs.replies_only)) && 'true' || 'false' }}
          DAILY_LIMIT: '15'     # ส่งสูงสุดกี่ฉบับต่อรอบ (ปรับได้ไม่เกิน 20)
          DELAY_SECONDS: '20'   # หน่วงเวลาระหว่างฉบับ (วินาที)
          GEMINI_MODEL: ${{ vars.GEMINI_MODEL }}                          # ไม่บังคับ: ค่าเริ่มต้น gemini-2.5-flash
          PDF_HAS_COURSE_SAMPLES: ${{ vars.PDF_HAS_COURSE_SAMPLES }}      # ไม่บังคับ: ตั้งเป็น true ถ้า PDF มีตัวอย่างหลักสูตรอยู่แล้ว
          GOOGLE_CREDENTIALS_JSON: ${{ secrets.GOOGLE_CREDENTIALS_JSON }}
          SPREADSHEET_ID: ${{ secrets.SPREADSHEET_ID }}
          GEMINI_API_KEY: ${{ secrets.GEMINI_API_KEY }}
          SMTP_HOST: ${{ secrets.SMTP_HOST }}
          SMTP_PORT: ${{ secrets.SMTP_PORT }}
          SMTP_USER: ${{ secrets.SMTP_USER }}
          SMTP_PASS: ${{ secrets.SMTP_PASS }}
          SENDER_EMAIL: ${{ secrets.SENDER_EMAIL }}  # ไม่บังคับ: ใช้เมื่อ SMTP_USER ไม่ใช่อีเมล
          IMAP_HOST: ${{ secrets.IMAP_HOST }}        # ไม่บังคับ: ถ้าว่างจะเดาจาก SMTP_HOST
          IMAP_PORT: ${{ secrets.IMAP_PORT }}        # ไม่บังคับ: ค่าเริ่มต้น 993
          REPORT_EMAIL: ${{ secrets.REPORT_EMAIL }}
          TELEGRAM_BOT_TOKEN: ${{ secrets.TELEGRAM_BOT_TOKEN }}  # ไม่บังคับ: แจ้งเตือนเข้า Telegram
          TELEGRAM_CHAT_ID: ${{ secrets.TELEGRAM_CHAT_ID }}
        run: python outreach.py

      # ถ้างานพังก่อนสคริปต์จะได้รายงาน (เช่น ติดตั้งไลบรารีไม่ได้) ให้แจ้งเข้า Telegram
      - name: Notify Telegram on failure
        # สคริปต์แจ้งข้อผิดพลาดของตัวเองแล้ว -> แจ้งเฉพาะกรณีพังก่อนถึงสคริปต์
        if: failure() && steps.outreach.outcome != 'failure'
        continue-on-error: true
        env:
          TELEGRAM_BOT_TOKEN: ${{ secrets.TELEGRAM_BOT_TOKEN }}
          TELEGRAM_CHAT_ID: ${{ secrets.TELEGRAM_CHAT_ID }}
          RUN_URL: ${{ github.server_url }}/${{ github.repository }}/actions/runs/${{ github.run_id }}
        run: |
          [ -n "$TELEGRAM_BOT_TOKEN" ] && [ -n "$TELEGRAM_CHAT_ID" ] || exit 0
          curl -sS --max-time 30 "https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendMessage" \
            --form-string "chat_id=${TELEGRAM_CHAT_ID}" \
            --form-string "text=❌ [Seedling] ระบบส่งเมลทำงานล้มเหลว ดูรายละเอียด: ${RUN_URL}" > /dev/null

      - name: Keep scheduled runs enabled
        if: always()
        continue-on-error: true
        env:
          GH_TOKEN: ${{ github.token }}
        run: gh api -X PUT "repos/${{ github.repository }}/actions/workflows/outreach.yml/enable"
