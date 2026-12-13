"""Personalized outreach automation for .docx files (Drafts, Parallel Send, Send-from-Drafts)."""

import argparse
import email
import imaplib
import os
import re
import smtplib
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from email.header import decode_header

from docx import Document

from email_utils import (
    build_email_message,
    convert_text_to_html,
    format_plain_signature,
    load_env_config,
    load_progress,
    save_progress,
)

DRAFTS_FOLDER = "[Gmail]/Drafts"
DEFAULT_PROGRESS_FILE = "progress_batch.json"
PRINT_LOCK = threading.Lock()
PROGRESS_LOCK = threading.Lock()


def parse_batch_docx(file_path, strip_existing_sig=False):
    """Parse personalized outreach entries (Batch/Numbered header, To, Subject, Body) from a .docx file."""
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"File not found: {file_path}")

    doc = Document(file_path)
    entries = []
    current = None
    header_re = re.compile(r"^(?:batch\b.*|\d+\.\s+.+)$", re.IGNORECASE)

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue

        if header_re.match(text):
            if current and current.get("to") and current.get("subject"):
                entries.append(current)
            current = {"header": text, "to": None, "subject": None, "body_paras": []}
            continue

        if text.lower().startswith("to:") and (current is None or current.get("subject")):
            if current and current.get("to") and current.get("subject"):
                entries.append(current)
            current = {"header": f"Entry {len(entries) + 1}", "to": text[3:].strip(), "subject": None, "body_paras": []}
            continue

        if current is None:
            current = {"header": f"Entry {len(entries) + 1}", "to": None, "subject": None, "body_paras": []}

        if text.lower().startswith("to:") and current.get("to") is None:
            current["to"] = text[3:].strip()
        elif text.lower().startswith("subject:") and current.get("subject") is None:
            current["subject"] = text[8:].strip()
        else:
            current["body_paras"].append(text)

    if current and current.get("to") and current.get("subject"):
        entries.append(current)

    if strip_existing_sig:
        for entry in entries:
            paras = entry["body_paras"]
            if paras and re.match(r"^(thanks|regards|best|best regards|sincerely)[,!.]?(?:\n|$)", paras[-1].strip(), re.IGNORECASE):
                entry["body_paras"] = paras[:-1]

    return entries


def format_body_paragraphs(paras):
    """Join body paragraphs cleanly while keeping bullet lists and labeled sections compact."""
    lines = []
    for i, raw in enumerate(paras):
        text = raw.strip()
        if not text:
            continue
        if i == 0:
            lines.append(text)
        else:
            prev = paras[i - 1].strip()
            if text.startswith(("- ", "* ")) and (prev.startswith(("- ", "* ")) or prev.lower().endswith("experience:")):
                lines.append("\n" + text)
            elif prev.lower().endswith("achievement:"):
                lines.append("\n" + text)
            else:
                lines.append("\n\n" + text)
    return "".join(lines)


def decode_mime_str(value):
    """Decode an RFC2047-encoded email header safely."""
    if not value:
        return ""
    parts = decode_header(value)
    decoded = []
    for text, charset in parts:
        if isinstance(text, bytes):
            decoded.append(text.decode(charset or "utf-8", errors="ignore"))
        else:
            decoded.append(text)
    return "".join(decoded)


def parse_recipients(to_header):
    """Split comma-separated To header into individual recipient addresses."""
    return [addr.strip() for addr in to_header.split(",") if addr.strip()]


def build_entry_message(entry, sender, sender_name, signature_text, resume_path):
    """Construct plain text, font-unified HTML, and MIME message for a single entry."""
    base_plain = format_body_paragraphs(entry["body_paras"])
    final_plain = base_plain
    if signature_text:
        final_plain = f"{base_plain}\n\n{format_plain_signature(signature_text)}"
    final_html = convert_text_to_html(base_plain, signature_text)

    return build_email_message(
        sender_email=sender["email"],
        sender_name=sender_name,
        to_header=entry["to"],
        subject=entry["subject"],
        plain_body=final_plain,
        html_body=final_html,
        resume_path=resume_path,
    ), final_plain


def worker_create_drafts(worker_id, indexed_entries, sender, config, signature_text, resume_path):
    """Create Gmail drafts in parallel via IMAP APPEND."""
    results = []
    mail = imaplib.IMAP4_SSL(config["imap_host"])
    mail.login(sender["email"], sender["password"])
    mail.select(f'"{DRAFTS_FOLDER}"')

    try:
        for idx, entry in indexed_entries:
            msg, _ = build_entry_message(entry, sender, config["sender_name"], signature_text, resume_path)
            res, data = mail.append(
                f'"{DRAFTS_FOLDER}"',
                "(\\Draft)",
                imaplib.Time2Internaldate(time.time()),
                msg.as_bytes(),
            )
            ok = res == "OK"
            results.append((idx, entry["header"], entry["to"], ok, data))
            with PRINT_LOCK:
                status_str = "Drafted" if ok else "FAILED"
                print(f"[Worker {worker_id}] [{idx}] {status_str}: {entry['header']} -> {entry['to']}", flush=True)
    finally:
        try:
            mail.logout()
        except Exception:
            pass

    return results


def worker_send_entries(worker_id, indexed_entries, sender, config, signature_text, resume_path, delay_seconds, progress, progress_file):
    """Send personalized entries in parallel via SMTP_SSL."""
    sent = []
    failed = []
    smtp = smtplib.SMTP_SSL(config["smtp_host"], config["smtp_port"])
    smtp.login(sender["email"], sender["password"])

    try:
        for pos, (idx, entry) in enumerate(indexed_entries):
            recipients = parse_recipients(entry["to"])
            msg, _ = build_entry_message(entry, sender, config["sender_name"], signature_text, resume_path)
            entry_key = f"{entry['to']}|{entry['subject']}"

            try:
                smtp.sendmail(sender["email"], recipients, msg.as_string())
                sent.append((idx, entry["header"], entry["to"]))
                with PROGRESS_LOCK:
                    if entry_key not in progress["sent_keys"]:
                        progress["sent_keys"].append(entry_key)
                    progress["failed_keys"].pop(entry_key, None)
                    save_progress(progress, progress_file)
                with PRINT_LOCK:
                    print(f"[Worker {worker_id}] [{idx}] Sent -> {entry['header']} ({entry['to']})", flush=True)
            except Exception as e:
                failed.append((idx, entry["header"], entry["to"], str(e)))
                with PROGRESS_LOCK:
                    progress["failed_keys"][entry_key] = str(e)
                    save_progress(progress, progress_file)
                with PRINT_LOCK:
                    print(f"[Worker {worker_id}] [{idx}] FAILED -> {entry['header']} ({entry['to']}): {e}", flush=True)

            if pos < len(indexed_entries) - 1 and delay_seconds > 0:
                time.sleep(delay_seconds)
    finally:
        try:
            smtp.quit()
        except Exception:
            pass

    return sent, failed


def send_existing_drafts(sender, config, subject_filter, signature_text, num_workers, delay_seconds, dry_run):
    """Fetch matching drafts from Gmail, optionally append signature, send in parallel, and remove sent drafts."""
    mail = imaplib.IMAP4_SSL(config["imap_host"])
    mail.login(sender["email"], sender["password"])
    mail.select(f'"{DRAFTS_FOLDER}"')

    status, data = mail.uid("search", None, "ALL")
    all_uids = data[0].split() if data and data[0] else []
    tasks = []

    for uid in all_uids:
        status, msg_data = mail.uid("fetch", uid, "(RFC822)")
        if status != "OK" or not msg_data or not msg_data[0]:
            continue

        orig_msg = email.message_from_bytes(msg_data[0][1])
        subject = decode_mime_str(orig_msg.get("Subject", "")).strip()
        if subject_filter and subject_filter.lower() not in subject.lower():
            continue

        to_header = decode_mime_str(orig_msg.get("To", "")).strip()
        recipients = parse_recipients(to_header)
        if not recipients:
            continue

        plain_body = ""
        if orig_msg.is_multipart():
            for part in orig_msg.walk():
                ct = part.get_content_type()
                cd = str(part.get("Content-Disposition"))
                if ct == "text/plain" and "attachment" not in cd and not plain_body:
                    plain_body = part.get_payload(decode=True).decode("utf-8", errors="ignore")
        else:
            plain_body = orig_msg.get_payload(decode=True).decode("utf-8", errors="ignore")

        final_plain = plain_body.strip()
        if signature_text:
            final_plain = f"{final_plain}\n\n{format_plain_signature(signature_text)}"
        final_html = convert_text_to_html(plain_body.strip(), signature_text)

        msg = build_email_message(
            sender_email=sender["email"],
            sender_name=config["sender_name"],
            to_header=to_header,
            subject=subject,
            plain_body=final_plain,
            html_body=final_html,
        )
        tasks.append({"uid": uid, "to": to_header, "recipients": recipients, "subject": subject, "msg_bytes": msg.as_bytes()})

    print(f"Found {len(tasks)} matching draft(s) in {DRAFTS_FOLDER}.")
    if dry_run or not tasks:
        for i, item in enumerate(tasks[:5], 1):
            print(f"  [{i}] To: {item['to']} | Subject: {item['subject']}")
        mail.logout()
        return

    workers_count = min(num_workers, len(tasks))
    chunks = [tasks[i::workers_count] for i in range(workers_count)]
    sent_uids = []
    failed = []

    def _send_chunk(w_id, chunk):
        local_sent = []
        local_failed = []
        smtp = smtplib.SMTP_SSL(config["smtp_host"], config["smtp_port"])
        smtp.login(sender["email"], sender["password"])
        try:
            for i, item in enumerate(chunk):
                try:
                    smtp.sendmail(sender["email"], item["recipients"], item["msg_bytes"])
                    local_sent.append(item["uid"])
                    with PRINT_LOCK:
                        print(f"[Worker {w_id}] Sent -> {item['to']} | {item['subject'][:50]}", flush=True)
                except Exception as e:
                    local_failed.append((item["to"], str(e)))
                    with PRINT_LOCK:
                        print(f"[Worker {w_id}] FAILED -> {item['to']}: {e}", flush=True)
                if i < len(chunk) - 1 and delay_seconds > 0:
                    time.sleep(delay_seconds)
        finally:
            try:
                smtp.quit()
            except Exception:
                pass
        return local_sent, local_failed

    with ThreadPoolExecutor(max_workers=workers_count) as executor:
        futures = [executor.submit(_send_chunk, w_id, chunk) for w_id, chunk in enumerate(chunks, 1) if chunk]
        for fut in as_completed(futures):
            s_uids, f_list = fut.result()
            sent_uids.extend(s_uids)
            failed.extend(f_list)

    if sent_uids:
        for uid in sent_uids:
            mail.uid("store", uid, "+FLAGS", "\\Deleted")
        mail.expunge()
        print(f"Removed {len(sent_uids)} sent draft(s) from {DRAFTS_FOLDER}.")

    mail.logout()
    print(f"Completed! Sent: {len(sent_uids)} / {len(tasks)} | Failed: {len(failed)}")


def main():
    parser = argparse.ArgumentParser(description="Personalized Batch Outreach Tool (.docx -> Drafts or Parallel Send)")
    parser.add_argument("--docx", type=str, default=None, help="Path to .docx file (defaults to BATCH_DOCX_PATH in .env)")
    parser.add_argument("--signature", type=str, default=None, help="Path to signature text file (defaults to SIGNATURE_FILE_PATH in .env)")
    parser.add_argument("--sender-index", type=int, default=1, help="1-based sender account index from .env (default: 1)")
    parser.add_argument("--workers", type=int, default=4, help="Parallel worker threads (default: 4)")
    parser.add_argument("--delay", type=float, default=2.0, help="Seconds between sends per worker (default: 2.0)")
    parser.add_argument("--attach-resume", action="store_true", help="Attach RESUME_PATH from .env")
    parser.add_argument("--strip-existing-sig", action="store_true", help="Strip trailing placeholder signature before appending yours")
    parser.add_argument("--mode", choices=["dry-run", "draft", "send", "send-drafts"], default="dry-run", help="Execution mode")
    parser.add_argument("--subject-filter", type=str, default="", help="Filter substring for --mode send-drafts")
    parser.add_argument("--progress-file", type=str, default=DEFAULT_PROGRESS_FILE, help="Progress file path for --mode send")
    parser.add_argument("--yes", action="store_true", help="Skip confirmation prompt for send modes")
    args = parser.parse_args()

    config = load_env_config()
    if not config["senders"]:
        print("Error: No senders configured in .env (set GMAIL_EMAIL_1 and GMAIL_APP_PASSWORD_1).")
        sys.exit(1)

    if args.sender_index < 1 or args.sender_index > len(config["senders"]):
        print(f"Error: --sender-index must be between 1 and {len(config['senders'])}.")
        sys.exit(1)

    sender = config["senders"][args.sender_index - 1]
    if args.mode != "dry-run" and not sender["password"]:
        print(f"Error: Missing app password for {sender['email']} in .env.")
        sys.exit(1)

    sig_path = args.signature or config["signature_path"]
    signature_text = ""
    if sig_path:
        if not os.path.exists(sig_path):
            print(f"Error: Signature file not found: {sig_path}")
            sys.exit(1)
        with open(sig_path, "r", encoding="utf-8") as f:
            signature_text = f.read().strip()

    resume_path = config["resume_path"] if args.attach_resume else ""
    if resume_path and not os.path.exists(resume_path):
        print(f"Error: Resume file not found: {resume_path}")
        sys.exit(1)

    print("==================================================")
    print("        Personalized Batch Outreach Tool          ")
    print("==================================================")
    print(f"Sender: {sender['email']}")
    print(f"Mode:   {args.mode.upper()}")

    if args.mode == "send-drafts":
        if not args.yes:
            confirm = input(f"\nSend matching drafts from {sender['email']}? (y/N): ")
            if confirm.lower() != "y":
                print("Cancelled.")
                sys.exit(0)
        send_existing_drafts(sender, config, args.subject_filter, signature_text, args.workers, args.delay, dry_run=False)
        return

    docx_path = args.docx or config["batch_docx_path"]
    if not docx_path:
        print("Error: Provide --docx <path> or set BATCH_DOCX_PATH in .env.")
        sys.exit(1)

    entries = parse_batch_docx(docx_path, strip_existing_sig=args.strip_existing_sig)
    print(f"Parsed {len(entries)} outreach entries from {docx_path}.")
    if not entries:
        sys.exit(0)

    if args.mode == "dry-run":
        print("\n*** DRY-RUN PREVIEW (First 2 entries) ***")
        for idx, entry in enumerate(entries[:2], 1):
            _, preview_plain = build_entry_message(entry, sender, config["sender_name"], signature_text, resume_path)
            print(f"\n--- Entry {idx}: {entry['header']} ---")
            print(f"To:      {entry['to']}")
            print(f"Subject: {entry['subject']}")
            print(f"Resume:  {os.path.basename(resume_path) if resume_path else 'None'}")
            print(f"Body:\n{preview_plain}")
        print("\nDry-run complete. Use --mode draft or --mode send to execute.")
        return

    if args.mode == "draft":
        workers_count = min(args.workers, len(entries))
        indexed = list(enumerate(entries, 1))
        chunks = [indexed[i::workers_count] for i in range(workers_count)]
        print(f"Creating {len(entries)} Gmail drafts across {workers_count} parallel workers...")
        all_results = []
        with ThreadPoolExecutor(max_workers=workers_count) as executor:
            futures = [
                executor.submit(worker_create_drafts, w_id, chunk, sender, config, signature_text, resume_path)
                for w_id, chunk in enumerate(chunks, 1)
                if chunk
            ]
            for fut in as_completed(futures):
                all_results.extend(fut.result())
        ok_count = sum(1 for r in all_results if r[3])
        print(f"\nFinished! Created {ok_count} / {len(entries)} drafts in {sender['email']}.")
        return

    # --mode send
    progress = load_progress(args.progress_file, {"sent_keys": [], "failed_keys": {}})
    sent_set = set(progress.get("sent_keys", []))
    pending = [(idx, e) for idx, e in enumerate(entries, 1) if f"{e['to']}|{e['subject']}" not in sent_set]

    print(f"Pending unsent entries: {len(pending)} (already sent: {len(entries) - len(pending)})")
    if not pending:
        print("All entries in this file have already been sent!")
        return

    if not args.yes:
        confirm = input(f"\nSend {len(pending)} emails directly from {sender['email']}? (y/N): ")
        if confirm.lower() != "y":
            print("Cancelled.")
            sys.exit(0)

    workers_count = min(args.workers, len(pending))
    chunks = [pending[i::workers_count] for i in range(workers_count)]
    print(f"Sending {len(pending)} emails across {workers_count} parallel workers...")

    all_sent = []
    all_failed = []
    with ThreadPoolExecutor(max_workers=workers_count) as executor:
        futures = [
            executor.submit(
                worker_send_entries,
                w_id,
                chunk,
                sender,
                config,
                signature_text,
                resume_path,
                args.delay,
                progress,
                args.progress_file,
            )
            for w_id, chunk in enumerate(chunks, 1)
            if chunk
        ]
        for fut in as_completed(futures):
            s_list, f_list = fut.result()
            all_sent.extend(s_list)
            all_failed.extend(f_list)

    print(f"\nFinished! Sent: {len(all_sent)} / {len(pending)} | Failed: {len(all_failed)}")


if __name__ == "__main__":
    main()
