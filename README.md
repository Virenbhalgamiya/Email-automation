# Email Automation Tool

A clean, easy-to-use Python email automation toolkit supporting two outreach workflows:

1. **Bulk Mode (`send_emails.py`)** — Send one `subject.txt` + `body.txt` (+ optional resume & signature) to a list of emails extracted from `.txt` or `.docx` files.
2. **Personalized Batch Mode (`send_batch_outreach.py`)** — Send custom per-recipient emails from a `.docx` file (create Gmail **Drafts** first for review, send directly in **parallel**, or send existing drafts).

---

## 1. Quick Setup (First Time Only)

1. **Install Python 3.10+** and create a virtual environment:
   ```powershell
   # Windows PowerShell
   python -m venv .venv
   .venv\Scripts\activate
   pip install -r requirements.txt
   ```
   *(If PowerShell blocks `activate`, run commands directly with `.venv\Scripts\python.exe ...`. On Mac/Linux use `source .venv/bin/activate`.)*

2. **Create your `.env` file** by copying `.env.example`:
   ```powershell
   copy .env.example .env
   ```
   Open `.env` and fill in:
   - `GMAIL_EMAIL_1`: Your Gmail address
   - `GMAIL_APP_PASSWORD_1`: A **16-character Gmail App Password** (enable **2-Step Verification** in Google Account -> Security, then search **App passwords** to generate one)
   - `SENDER_NAME`: Your display name (optional)
   - `RESUME_PATH`: Path to your resume PDF, or leave blank if you don't want an attachment

3. **Create your email content files**:
   ```powershell
   copy subject.example.txt subject.txt
   copy body.example.txt body.txt
   copy signature.example.txt signature.txt
   copy emails.example.txt emails.txt
   ```
   Edit `subject.txt`, `body.txt`, and `signature.txt` with your own text.
   - If you don't want a signature appended automatically, either delete `signature.txt` or leave `SIGNATURE_FILE_PATH=` blank in `.env`.
   - Supports `- bullet points`, `**bold text**`, URLs, and `[Link Text](https://...)` markdown links.
   - Everything renders in a consistent `Arial 14px` font across body and signature.

4. **Send a test email to yourself first**:
   ```powershell
   python send_test.py
   ```
   Check your inbox to verify formatting, links, signature, and attachment!

---

## 2. Mode A: Bulk Email Sending (`send_emails.py`)

Put your recipient email addresses inside a `.txt` or `.docx` file and set `WORD_FILE_PATHS` in `.env`.

1. **Preview safely (no emails sent):**
   ```powershell
   python send_emails.py --dry-run
   ```
2. **Send sequentially:**
   ```powershell
   python send_emails.py
   ```
3. **Send in parallel (faster, e.g., 4 workers in one command):**
   ```powershell
   python send_emails.py --workers 4
   ```

Progress is automatically saved to `progress.json` so re-running never double-emails anyone already sent.

---

## 3. Mode B: Personalized Batch Outreach (`send_batch_outreach.py`)

Use this when each company/person has a custom email inside a `.docx` file formatted like:

```text
Batch 1 - Acme Corp
To: founder@acme.com
Subject: Application for Product Role | Your Name

Hi [Name],

Custom paragraph tailored to Acme Corp...
```

### Commands:
1. **Preview parsed emails & signature (no emails sent):**
   ```powershell
   python send_batch_outreach.py --docx "path\to\Batch.docx" --mode dry-run
   ```
2. **Create Gmail Drafts in parallel (so you can review before sending):**
   ```powershell
   python send_batch_outreach.py --docx "path\to\Batch.docx" --mode draft --workers 4
   ```
3. **Send directly in parallel:**
   ```powershell
   python send_batch_outreach.py --docx "path\to\Batch.docx" --mode send --workers 4
   ```
   - Add `--attach-resume` if you want to attach `RESUME_PATH` from `.env`.
   - Add `--strip-existing-sig` if your `.docx` ends with a placeholder `Thanks,\nYour Name` block you want replaced by `signature.txt`.
4. **Send drafts you already reviewed in Gmail (appending `signature.txt`):**
   ```powershell
   python send_batch_outreach.py --mode send-drafts --subject-filter "Application" --workers 4
   ```

---

## 4. Tips & Limits

* **Gmail Daily Limit:** Free `@gmail.com` accounts allow ~500 emails per 24 hours. Keep `MAX_EMAILS_PER_RUN=400` (or lower) in `.env` to avoid temporary lockouts.
* **Duplicate Protection:** Sent recipients are tracked in `progress.json` (Bulk Mode) and `progress_batch.json` (Batch Mode) so re-running never double-emails anyone.
* **Mac/Linux:** Replace `copy` with `cp` when copying `.example` files.
