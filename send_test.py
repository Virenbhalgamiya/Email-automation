"""Send a single test email using .env settings to verify formatting and SMTP login."""

import argparse
import os
import smtplib
import sys

from email_utils import (
    build_email_message,
    convert_text_to_html,
    format_plain_signature,
    load_env_config,
)


def send_test_email(to_override=None, sender_index=1):
    """Send a test email to yourself (or --to) using the configured .env sender."""
    config = load_env_config()
    if not config["senders"]:
        print("Error: No senders configured in .env (set GMAIL_EMAIL_1 and GMAIL_APP_PASSWORD_1).")
        sys.exit(1)

    if sender_index < 1 or sender_index > len(config["senders"]):
        print(f"Error: --sender-index must be between 1 and {len(config['senders'])}.")
        sys.exit(1)

    sender = config["senders"][sender_index - 1]
    email_to = to_override or sender["email"]

    if not os.path.exists(config["subject_path"]):
        print(f"Error: Subject file not found: {config['subject_path']}")
        sys.exit(1)
    if not os.path.exists(config["body_path"]):
        print(f"Error: Body file not found: {config['body_path']}")
        sys.exit(1)

    with open(config["subject_path"], "r", encoding="utf-8") as f:
        subject = f.read().strip()
    with open(config["body_path"], "r", encoding="utf-8") as f:
        raw_body = f.read().strip()

    signature_text = ""
    if config["signature_path"] and os.path.exists(config["signature_path"]):
        with open(config["signature_path"], "r", encoding="utf-8") as f:
            signature_text = f.read().strip()

    plain_body = raw_body
    if signature_text:
        plain_body = f"{raw_body}\n\n{format_plain_signature(signature_text)}"
    html_body = convert_text_to_html(raw_body, signature_text)

    resume_path = config["resume_path"]
    if resume_path and not os.path.exists(resume_path):
        print(f"Error: Resume file not found: {resume_path}")
        sys.exit(1)

    print(f"Sending test email from {sender['email']} to {email_to}...")
    server = smtplib.SMTP_SSL(config["smtp_host"], config["smtp_port"])
    server.login(sender["email"], sender["password"])

    msg = build_email_message(
        sender_email=sender["email"],
        sender_name=config["sender_name"],
        to_header=email_to,
        subject=subject,
        plain_body=plain_body,
        html_body=html_body,
        resume_path=resume_path,
    )
    server.sendmail(sender["email"], [email_to], msg.as_string())
    server.quit()
    print("Success! Check your inbox.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Send a test email using .env configuration")
    parser.add_argument("--to", type=str, default=None, help="Recipient email (defaults to your GMAIL_EMAIL_1)")
    parser.add_argument("--sender-index", type=int, default=1, help="1-based sender account index from .env")
    args = parser.parse_args()
    send_test_email(to_override=args.to, sender_index=args.sender_index)
