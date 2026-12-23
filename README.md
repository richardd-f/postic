# Postic

**Postic** is a local web and CLI tool for sending personalized HTML emails from an Excel (`.xlsx`) file via Gmail SMTP.

## Use Case

Use Postic when you need to send the same HTML email design to many recipients with different details (for example, congratulatory award emails, announcements, or invitations). It automatically detects every `{{VARIABLE_NAME}}` placeholder inside your HTML template and subject line, maps them to matching columns in Excel, lets you preview each email before sending, and delivers them one by one with a configurable delay.

## Setup

1. Install Python 3.10+ and dependencies:
   ```powershell
   python -m pip install -r requirements.txt
   ```
2. Copy `.env.example` to `.env`:
   ```powershell
   Copy-Item .env.example .env
   ```
3. Fill in `.env` with your Gmail credentials (`GMAIL_USER`, `GMAIL_APP_PASSWORD`, `SENDER_NAME`, and `EMAIL_SUBJECT`).

### Getting a Gmail App Password

1. Open [myaccount.google.com/security](https://myaccount.google.com/security) and make sure **2-Step Verification** is turned on.
2. Search for **App passwords** and open it.
3. Enter a name (for example `Postic`) and click **Create**.
4. Copy the 16-character password into `GMAIL_APP_PASSWORD` in `.env`.

## How to Use

### Web UI (Recommended)

Double-click `run_app.bat`, or run:

```powershell
python main.py --ui
```

1. Select a template from the top bar, or click **Template Baru** to upload a new `.html` / `.zip` template (or paste HTML).
2. Click **Format Excel** to download a ready-to-fill `.xlsx` matching the template's placeholders.
3. Drag and drop your filled `.xlsx` file into the upload area.
4. Click any recipient row to preview the email (Desktop or Mobile view).
5. Choose **Embed** (downloads and embeds via CID) or **URL** (keeps direct link) separately for each detected image variable, and click **Static Images** to choose **Local** (embed CID) or **Direct URL** for each static template image.
6. Check the recipients you want to email, click **Kirim**, review the recipient list, and confirm.

Your settings (selected template, subject, image modes, preview view, and last `.xlsx` file) are automatically saved locally and restored the next time you open Postic.

### CLI

- Generate an Excel file from `template.html`:
  ```powershell
  python main.py --init-excel
  ```
- Preview rendered emails in `output_preview/` without sending:
  ```powershell
  python main.py --preview
  ```
- Send emails via Gmail SMTP (logs results to `send_log.csv`):
  ```powershell
  python main.py --send
  ```

### Adding New Variables

Add any `{{NEW_VARIABLE}}` placeholder to your HTML template (or subject line) and add a column with the same name in Excel. Postic picks it up automatically with no code changes needed.

## Generating Recipient Excel (`/generateExcel`)

1. Add your `GEMINI_API_KEY` from Google AI Studio to `.env` (optional `GEMINI_MODEL`, default `gemini-2.5-flash`).
2. Open **Generate Excel** from the top navigation bar (or visit `http://127.0.0.1:5000/generateExcel`).
3. Enter the `monthly_ig_url` (`img_index=1` is the monthly cover, `img_index=2..N` are the winner slides) and upload your trusted source Excel (`Prestasi UCS`).
4. Click **Generate Excel**. Postic extracts the carousel slides, reads each poster with Gemini Vision, matches students and achievements against your trusted Excel, normalizes `STUDENT_PROGRAM` as `{PRODI} - {YYYY}`, and flags issues in the rightmost `WARNING` column (**green** `OK`, **orange** `WARNING`, **red** `FAILED`).
5. Review or edit rows inline, then click **Download Excel (.xlsx)** or **Buka di Postic**.

*Tip:* If Instagram temporarily rate-limits scraping, expand **Fallback Manual** to paste slide image URLs or upload the slide images directly.
