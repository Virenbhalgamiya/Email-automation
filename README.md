# Email Automation Tool

Send job outreach emails cleanly from Gmail using either:
- **Bulk Mode (`send_emails.py`)** — Send one `subject.txt` + `body.txt` (+ optional resume & signature) to a list of emails (e.g. `verified_sent_emails.docx`).
- **Personalized Batch Mode (`send_batch_outreach.py`)** — Send custom per-company emails from a `.docx` file (create Gmail **Drafts** first or send in **parallel**).

---

## Quick Setup (5 Minutes, One-Time)

### Step 1: Clone & auto-create starter files
Open PowerShell (Windows) or Terminal (Mac/Linux) and paste this whole block:

**Windows PowerShell:**
```powershell
git clone https://github.com/Virenbhalgamiya/Email-automation.git
cd Email-automation
python -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
copy .env.example .env
copy subject.example.txt subject.txt
copy body.example.txt body.txt
copy signature.example.txt signature.txt
copy emails.example.txt emails.txt
```

**Mac / Linux:**
```bash
git clone https://github.com/Virenbhalgamiya/Email-automation.git
cd Email-automation
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
cp .env.example .env
cp subject.example.txt subject.txt
cp body.example.txt body.txt
cp signature.example.txt signature.txt
cp emails.example.txt emails.txt
```

### Step 2: Edit only these 4 files
1. **`.env`** — Fill in:
   - `GMAIL_EMAIL_1`: Your Gmail address
   - `GMAIL_APP_PASSWORD_1`: Your **16-character Gmail App Password** *(Google Account -> Security -> enable 2-Step Verification -> search "App passwords" -> generate one)*
   - `SENDER_NAME`: Your full name
   - `WORD_FILE_PATHS`: If you received `verified_sent_emails.docx`, drop it inside this folder and set `WORD_FILE_PATHS=verified_sent_emails.docx`
   - `RESUME_PATH`: Full path to your resume PDF (or leave blank to send without an attachment)
2. **`subject.txt`** — Your email subject line.
3. **`body.txt`** — Your email body *(supports `- ` bullets, `**bold**`, and URLs)*.
4. **`signature.txt`** — Your signature *(or leave `SIGNATURE_FILE_PATH=` blank in `.env` if you don't want one)*.

### Step 3: Send a test email to yourself
```powershell
.venv\Scripts\python.exe send_test.py
```
*(Mac/Linux: replace `.venv\Scripts\python.exe` with `.venv/bin/python`.)*
Check your inbox to verify formatting, signature, links, and resume!

---

## Daily Sending: Bulk Mode (`send_emails.py`)

```powershell
# 1. Preview first (sends nothing)
.venv\Scripts\python.exe send_emails.py --dry-run

# 2. Send in parallel (4 workers at once)
.venv\Scripts\python.exe send_emails.py --workers 4
```

* **Resume-safe:** Sent addresses are saved in `progress.json`, so running it again next day automatically continues from where you stopped without emailing anyone twice.
* **Daily Limit:** Gmail allows ~500 emails/day per free account (`MAX_EMAILS_PER_RUN=400` and `EMAILS_PER_SENDER=100` by default in `.env`). You can add `GMAIL_EMAIL_2` / `GMAIL_APP_PASSWORD_2` in `.env` if you want to rotate across multiple accounts.

---

## Optional: Personalized Batch Mode (`send_batch_outreach.py`)

Use this only if you have a `.docx` where **each company has a custom message** formatted like:

```text
Batch 1 - Acme Corp
To: founder@acme.com
Subject: Application for Product Role | Your Name

Hi [Name],

Custom paragraph tailored to Acme Corp...
```

```powershell
# Preview parsed emails + signature
.venv\Scripts\python.exe send_batch_outreach.py --docx "Batch.docx" --mode dry-run

# Create Gmail Drafts in parallel (review in Gmail before sending)
.venv\Scripts\python.exe send_batch_outreach.py --docx "Batch.docx" --mode draft --workers 4

# Or send directly in parallel (+ --attach-resume if needed)
.venv\Scripts\python.exe send_batch_outreach.py --docx "Batch.docx" --mode send --workers 4

# Send drafts you already reviewed in Gmail (appending signature.txt)
.venv\Scripts\python.exe send_batch_outreach.py --mode send-drafts --subject-filter "Application" --workers 4
```
