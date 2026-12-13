"""Shared configuration, parsing, formatting, and email-building utilities."""

import html
import json
import os
import re
import sys
import time
from email import encoders
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from docx import Document
from dotenv import load_dotenv

EMAIL_REGEX = r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}"


def load_env_config():
    """Load and return environment configuration from .env."""
    load_dotenv()

    senders = []
    i = 1
    while True:
        email_addr = os.getenv(f"GMAIL_EMAIL_{i}", "").strip()
        password = os.getenv(f"GMAIL_APP_PASSWORD_{i}", "").strip()
        if not email_addr:
            if i == 1:
                legacy_email = os.getenv("GMAIL_EMAIL", "").strip()
                legacy_password = os.getenv("GMAIL_APP_PASSWORD", "").strip()
                if legacy_email:
                    senders.append({"email": legacy_email, "password": legacy_password})
            break
        senders.append({"email": email_addr, "password": password})
        i += 1

    return {
        "senders": senders,
        "sender_name": os.getenv("SENDER_NAME", "").strip(),
        "smtp_host": os.getenv("SMTP_HOST", "smtp.gmail.com").strip() or "smtp.gmail.com",
        "smtp_port": int(os.getenv("SMTP_PORT", "465")),
        "imap_host": os.getenv("IMAP_HOST", "imap.gmail.com").strip() or "imap.gmail.com",
        "word_files": [p.strip() for p in os.getenv("WORD_FILE_PATHS", "").split(",") if p.strip()],
        "batch_docx_path": os.getenv("BATCH_DOCX_PATH", "").strip(),
        "resume_path": os.getenv("RESUME_PATH", "").strip(),
        "subject_path": os.getenv("SUBJECT_FILE_PATH", "subject.txt").strip() or "subject.txt",
        "body_path": os.getenv("BODY_FILE_PATH", "body.txt").strip() or "body.txt",
        "signature_path": os.getenv("SIGNATURE_FILE_PATH", "").strip(),
        "min_delay": int(os.getenv("MIN_DELAY_SECONDS", "30")),
        "max_delay": int(os.getenv("MAX_DELAY_SECONDS", "90")),
        "emails_per_sender": int(os.getenv("EMAILS_PER_SENDER", "35")),
        "max_emails_per_run": int(os.getenv("MAX_EMAILS_PER_RUN", "400")),
    }


def format_from_header(email_addr, sender_name=""):
    """Format the From header with an optional display name."""
    if sender_name:
        return f"{sender_name} <{email_addr}>"
    return email_addr


def extract_emails_from_file(file_path):
    """Extract unique-order email addresses from a .docx or .txt file."""
    if not os.path.exists(file_path):
        print(f"Error: File not found at: {file_path}")
        return []

    try:
        if file_path.lower().endswith(".txt"):
            with open(file_path, "r", encoding="utf-8") as f:
                text_content = f.read()
        else:
            doc = Document(file_path)
            full_text = [para.text for para in doc.paragraphs]
            for table in doc.tables:
                for row in table.rows:
                    full_text.append(" ".join(cell.text for cell in row.cells))
            text_content = "\n".join(full_text)

        emails = re.findall(EMAIL_REGEX, text_content)
        return [addr.strip().lower() for addr in emails]
    except Exception as e:
        print(f"Error reading {file_path}: {e}")
        return []


def load_progress(filename, default_data=None):
    """Load JSON progress file if it exists, otherwise return default structure."""
    if default_data is None:
        default_data = {"sent_emails": [], "failed_emails": {}}
    if os.path.exists(filename):
        try:
            with open(filename, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return json.loads(json.dumps(default_data))


def save_progress(progress, filename):
    """Persist JSON progress atomically enough for local CLI runs."""
    try:
        with open(filename, "w", encoding="utf-8") as f:
            json.dump(progress, f, indent=4)
    except Exception as e:
        print(f"Warning: Could not save progress file {filename}: {e}")


def countdown_timer(seconds):
    """Display a live terminal countdown between sends."""
    for i in range(seconds, 0, -1):
        sys.stdout.write(f"\rWaiting... {i} seconds remaining before next email ")
        sys.stdout.flush()
        time.sleep(1)
    sys.stdout.write("\r" + " " * 65 + "\r")
    sys.stdout.flush()


def _render_inline_formatting(escaped_text):
    """Convert **bold**, [label](url), and bare URLs inside already HTML-escaped text."""
    # Bold: **text**
    rendered = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", escaped_text)

    # Markdown links: [label](url or mailto)
    md_link_re = re.compile(r"\[([^\]]+)\]\(((?:https?://|mailto:)[^\s)]+)\)")
    placeholders = []

    def _replace_md_link(match):
        label, url = match.group(1), match.group(2)
        tag = f'<a href="{url}" target="_blank" style="color: #1a73e8; text-decoration: underline;">{label}</a>'
        placeholders.append(tag)
        return f"__LINK_TOKEN_{len(placeholders) - 1}__"

    rendered = md_link_re.sub(_replace_md_link, rendered)

    # Bare URLs: https://..., http://..., github.com/..., linkedin.com/...
    bare_url_re = re.compile(r"(https?://[^\s<]+|(?:github\.com|linkedin\.com)/[^\s<]+)")

    def _replace_bare_url(match):
        url_text = match.group(0)
        trailing = ""
        while url_text and url_text[-1] in ".,;:!?)":
            trailing = url_text[-1] + trailing
            url_text = url_text[:-1]
        href = url_text if url_text.startswith(("http://", "https://")) else f"https://{url_text}"
        return f'<a href="{href}" target="_blank" style="color: #1a73e8; text-decoration: underline;">{url_text}</a>{trailing}'

    rendered = bare_url_re.sub(_replace_bare_url, rendered)

    for idx, tag in enumerate(placeholders):
        rendered = rendered.replace(f"__LINK_TOKEN_{idx}__", tag)

    return rendered


def format_plain_signature(signature_text):
    """Convert markdown links in signature text into clean plain-text links."""
    if not signature_text:
        return ""
    md_link_re = re.compile(r"\[([^\]]+)\]\(([^)]+)\)")

    def _plain_link(match):
        label, target = match.group(1), match.group(2)
        clean_target = target[7:] if target.startswith("mailto:") else target
        return f"{label} <{clean_target}>"

    return md_link_re.sub(_plain_link, signature_text.strip())


def convert_text_to_html(body_text, signature_text=""):
    """Convert plain-text body (and optional signature) into font-unified Arial HTML."""
    base_style = "font-family: Arial, sans-serif; font-size: 14px; line-height: 1.6; color: #222222;"
    normalized = body_text.replace("\r\n", "\n").strip()
    blocks = re.split(r"\n{2,}", normalized)

    html_parts = []
    for block in blocks:
        lines = [line.rstrip() for line in block.split("\n") if line.strip()]
        if not lines:
            continue

        has_bullets = any(l.strip().startswith(("- ", "* ")) for l in lines)
        if has_bullets:
            header_lines = []
            list_items = []
            for line in lines:
                stripped = line.strip()
                if stripped.startswith(("- ", "* ")):
                    item_html = _render_inline_formatting(html.escape(stripped[2:].strip()))
                    list_items.append(f'<li style="margin-bottom: 4px; {base_style}">{item_html}</li>')
                else:
                    if list_items:
                        html_parts.append(
                            f'<ul style="margin: 0 0 14px 20px; padding: 0; {base_style}">{"".join(list_items)}</ul>'
                        )
                        list_items = []
                    header_lines.append(_render_inline_formatting(html.escape(stripped)))
            if header_lines:
                html_parts.append(f'<p style="margin: 0 0 6px 0; {base_style}">{"<br>".join(header_lines)}</p>')
            if list_items:
                html_parts.append(
                    f'<ul style="margin: 0 0 14px 20px; padding: 0; {base_style}">{"".join(list_items)}</ul>'
                )
        else:
            escaped_lines = [_render_inline_formatting(html.escape(l.strip())) for l in lines]
            html_parts.append(f'<p style="margin: 0 0 14px 0; {base_style}">{"<br>".join(escaped_lines)}</p>')

    sig_html = ""
    if signature_text and signature_text.strip():
        sig_lines = [
            _render_inline_formatting(html.escape(l.rstrip()))
            for l in signature_text.replace("\r\n", "\n").strip().split("\n")
        ]
        sig_divs = "".join(f"<div>{line if line else '&nbsp;'}</div>" for line in sig_lines)
        sig_html = f'<br><div class="gmail_signature" style="{base_style}">{sig_divs}</div>'

    return f"""<html>
  <body style="{base_style}">
    {"".join(html_parts)}{sig_html}
  </body>
</html>"""


def build_email_message(sender_email, sender_name, to_header, subject, plain_body, html_body, resume_path=""):
    """Build a MIME message with plain/HTML alternatives and optional attachment."""
    alt_part = MIMEMultipart("alternative")
    alt_part.attach(MIMEText(plain_body, "plain", "utf-8"))
    alt_part.attach(MIMEText(html_body, "html", "utf-8"))

    if resume_path:
        msg = MIMEMultipart("mixed")
        msg.attach(alt_part)
        resume_name = os.path.basename(resume_path)
        with open(resume_path, "rb") as attachment:
            part = MIMEBase("application", "octet-stream")
            part.set_payload(attachment.read())
            encoders.encode_base64(part)
            part.add_header("Content-Disposition", f'attachment; filename="{resume_name}"')
            msg.attach(part)
    else:
        msg = alt_part

    msg["From"] = format_from_header(sender_email, sender_name)
    msg["To"] = to_header
    msg["Subject"] = subject
    return msg
