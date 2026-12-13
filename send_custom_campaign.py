"""Legacy slice-based custom outreach runner configured entirely via .env and CLI flags."""

import argparse
import glob
import os
import random
import re
import smtplib
import sys
import time
from docx import Document

from email_utils import (
    build_email_message,
    convert_text_to_html,
    countdown_timer,
    load_env_config,
    load_progress,
    save_progress,
)


def parse_docx_entries(file_path):
    """Parse numbered custom outreach entries from a .docx file."""
    doc = Document(file_path)
    entries = []
    current_entry = None

    num_header_pattern = re.compile(r"^(\d+)\.\s+(.+)$")
    inline_pattern = re.compile(
        r"^To:\s*([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})(?:\s*\(([^)]+)\))?\s+Subject:\s*(.+)$",
        re.IGNORECASE,
    )
    to_pattern = re.compile(
        r"^To:\s*([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})(?:\s*\(([^)]+)\))?$",
        re.IGNORECASE,
    )
    subject_pattern = re.compile(r"^Subject:\s*(.+)$", re.IGNORECASE)

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue

        header_match = num_header_pattern.match(text)
        if header_match:
            if current_entry:
                entries.append(current_entry)
            current_entry = {
                "index": len(entries),
                "original_num": int(header_match.group(1)),
                "company_raw": header_match.group(2).strip(),
                "to_email": None,
                "to_name_raw": None,
                "subject": None,
                "body_paragraphs": [],
            }
            continue

        if not current_entry:
            continue

        inline_match = inline_pattern.match(text)
        if inline_match:
            current_entry["to_email"] = inline_match.group(1).strip()
            if inline_match.group(2):
                current_entry["to_name_raw"] = inline_match.group(2).strip()
            current_entry["subject"] = inline_match.group(3).strip()
            continue

        to_match = to_pattern.match(text)
        if to_match:
            current_entry["to_email"] = to_match.group(1).strip()
            if to_match.group(2):
                current_entry["to_name_raw"] = to_match.group(2).strip()
            continue

        sub_match = subject_pattern.match(text)
        if sub_match:
            current_entry["subject"] = sub_match.group(1).strip()
            continue

        current_entry["body_paragraphs"].append(text)

    if current_entry:
        entries.append(current_entry)

    return entries


def clean_and_format_body(body_paragraphs):
    """Split trailing inline URLs onto separate paragraphs and render HTML."""
    clean_paras = []
    for para in body_paragraphs:
        if "http://" in para or "https://" in para:
            parts = re.split(r"\s+(?=https?://)", para)
            clean_paras.extend(part.strip() for part in parts if part.strip())
        else:
            clean_paras.append(para)

    plain_text = "\n\n".join(clean_paras)
    return plain_text, convert_text_to_html(plain_text)


def merge_worker_progress(account_tag):
    """Merge per-worker custom campaign progress files into the account's global file."""
    global_filename = f"progress_custom_{account_tag}.json"
    global_progress = load_progress(global_filename, {"sent_indices": [], "failed_indices": {}})

    worker_files = glob.glob(f"progress_custom_{account_tag}_worker_*.json")
    if not worker_files:
        return

    print(f"\nMerging {len(worker_files)} worker progress files into {global_filename}...")
    merged_any = False

    for filename in worker_files:
        try:
            worker_data = load_progress(filename, {"sent_indices": [], "failed_indices": {}})
            for idx in worker_data.get("sent_indices", []):
                if idx not in global_progress["sent_indices"]:
                    global_progress["sent_indices"].append(idx)
                    merged_any = True

            for idx_str, err in worker_data.get("failed_indices", {}).items():
                if int(idx_str) not in global_progress["sent_indices"]:
                    global_progress["failed_indices"][idx_str] = err
                    merged_any = True

            os.remove(filename)
            print(f"Merged and removed {filename}")
        except Exception as e:
            print(f"Error merging {filename}: {e}")

    if merged_any:
        global_progress["sent_indices"].sort()
        save_progress(global_progress, global_filename)
        print("Global custom progress updated.")


def main():
    parser = argparse.ArgumentParser(description="Custom Outreach Campaign Manager (.env configured)")
    parser.add_argument("--sender-index", type=int, default=1, help="1-based sender index from .env (default: 1)")
    parser.add_argument("--start-idx", type=int, default=0, help="Start index (inclusive) of target slice")
    parser.add_argument("--end-idx", type=int, default=None, help="End index (exclusive) of target slice")
    parser.add_argument("--worker", type=int, default=None, help="Worker ID")
    parser.add_argument("--total-workers", type=int, default=None, help="Total workers count")
    parser.add_argument("--min-delay", type=int, default=1, help="Minimum delay between emails")
    parser.add_argument("--max-delay", type=int, default=2, help="Maximum delay between emails")
    parser.add_argument("--docx-path", type=str, default=None, help="Path to .docx file (defaults to BATCH_DOCX_PATH in .env)")
    parser.add_argument("--dry-run", action="store_true", help="Merge worker progress and preview stats")
    parser.add_argument("--execute", action="store_true", help="Send emails (otherwise runs dry-run)")
    args = parser.parse_args()

    config = load_env_config()
    if not config["senders"]:
        print("Error: No senders configured in .env.")
        sys.exit(1)
    if args.sender_index < 1 or args.sender_index > len(config["senders"]):
        print(f"Error: --sender-index must be between 1 and {len(config['senders'])}.")
        sys.exit(1)

    sender = config["senders"][args.sender_index - 1]
    sender_email = sender["email"]
    sender_password = sender["password"]
    account_tag = sender_email.split("@")[0]
    global_progress_file = f"progress_custom_{account_tag}.json"

    if args.dry_run:
        merge_worker_progress(account_tag)
        if not args.docx_path and not config["batch_docx_path"]:
            sys.exit(0)

    docx_path = args.docx_path or config["batch_docx_path"]
    if not docx_path or not os.path.exists(docx_path):
        print(f"Error: Provide a valid --docx-path or set BATCH_DOCX_PATH in .env (got: {docx_path})")
        sys.exit(1)

    all_entries = parse_docx_entries(docx_path)
    target_entries = all_entries[args.start_idx : args.end_idx]

    global_progress = load_progress(global_progress_file, {"sent_indices": [], "failed_indices": {}})
    pending_in_slice = [e for e in target_entries if e["index"] not in set(global_progress["sent_indices"])]

    if args.worker is not None and args.total_workers is not None:
        pending_in_slice = [e for i, e in enumerate(pending_in_slice) if i % args.total_workers == args.worker]
        progress_file = f"progress_custom_{account_tag}_worker_{args.worker}.json"
        worker_desc = f"[Worker {args.worker} of {args.total_workers}]"
        time.sleep(args.worker * 4.0)
    else:
        progress_file = global_progress_file
        worker_desc = "[Single Worker]"

    print("==================================================")
    print("        Custom Recruiter Outreach Tool")
    print("==================================================")
    print(f"Account:   {sender_email}")
    print(f"Partition: {worker_desc}")
    print(f"Pending:   {len(pending_in_slice)}")
    print(f"Mode:      {'EXECUTE' if args.execute else 'DRY-RUN'}")

    progress = load_progress(progress_file, {"sent_indices": [], "failed_indices": {}})
    pending_entries = [e for e in pending_in_slice if e["index"] not in set(progress["sent_indices"])]

    if not pending_entries:
        print("\nAll entries in this partition have already been sent!")
        sys.exit(0)

    if not args.execute:
        print("\n*** DRY-RUN PREVIEW (First 3 entries) ***")
        for j, entry in enumerate(pending_entries[:3], 1):
            plain_body, _ = clean_and_format_body(entry["body_paragraphs"])
            print(f"\n[{j}/{len(pending_entries)}] {entry['company_raw']} -> {entry['to_email']}")
            print(f"  Subject: {entry['subject']}")
            print(f"  Body (First 150 chars): {plain_body[:150]}...")
        print("\nDry-run completed. Run with --execute to start mailing.")
        sys.exit(0)

    resume_path = config["resume_path"]
    if resume_path and not os.path.exists(resume_path):
        print(f"Warning: Resume path not found ({resume_path}). Sending without attachment.")
        resume_path = ""

    server = None
    sent_this_session = 0
    try:
        for idx, entry in enumerate(pending_entries, 1):
            recipient = entry["to_email"]
            plain_body, html_body = clean_and_format_body(entry["body_paragraphs"])
            print(f"[{idx}/{len(pending_entries)}] Sending to {recipient} (Index {entry['index']})...", end="", flush=True)

            try:
                if server is None:
                    server = smtplib.SMTP_SSL(config["smtp_host"], config["smtp_port"])
                    server.login(sender_email, sender_password)

                msg = build_email_message(
                    sender_email=sender_email,
                    sender_name=config["sender_name"],
                    to_header=recipient,
                    subject=entry["subject"],
                    plain_body=plain_body,
                    html_body=html_body,
                    resume_path=resume_path,
                )
                server.sendmail(sender_email, [recipient], msg.as_string())
                print(" Success!")

                progress["sent_indices"].append(entry["index"])
                progress["failed_indices"].pop(str(entry["index"]), None)
                save_progress(progress, progress_file)
                sent_this_session += 1

                if idx < len(pending_entries):
                    countdown_timer(random.randint(args.min_delay, args.max_delay))
            except Exception as e:
                print(f" Failed! Error: {e}")
                progress["failed_indices"][str(entry["index"])] = str(e)
                save_progress(progress, progress_file)
                if server:
                    try:
                        server.quit()
                    except Exception:
                        pass
                    server = None
                if isinstance(e, smtplib.SMTPAuthenticationError):
                    print("Critical: SMTP Authentication failed. Stopping execution.")
                    break
                time.sleep(5)
    finally:
        if server:
            try:
                server.quit()
            except Exception:
                pass

    print(f"\nSession finished for {sender_email}. Sent: {sent_this_session}")


if __name__ == "__main__":
    main()
