"""Slice-based bulk campaign runner configured entirely via .env and CLI flags."""

import argparse
import glob
import os
import random
import smtplib
import sys
import time

from email_utils import (
    build_email_message,
    convert_text_to_html,
    countdown_timer,
    extract_emails_from_file,
    format_plain_signature,
    load_env_config,
    load_progress,
    save_progress,
)


def merge_worker_progress(account_tag):
    """Merge per-worker progress files into the account's global progress file."""
    global_filename = f"progress_p2_{account_tag}.json"
    global_progress = load_progress(global_filename)

    worker_files = glob.glob(f"progress_p2_{account_tag}_worker_*.json")
    if not worker_files:
        return

    print(f"\nMerging {len(worker_files)} worker progress files into {global_filename}...")
    merged_any = False

    for filename in worker_files:
        try:
            worker_data = load_progress(filename)
            for addr in worker_data.get("sent_emails", []):
                if addr not in global_progress["sent_emails"]:
                    global_progress["sent_emails"].append(addr)
                    merged_any = True

            for addr, err in worker_data.get("failed_emails", {}).items():
                if addr not in global_progress["sent_emails"]:
                    global_progress["failed_emails"][addr] = err
                    merged_any = True

            os.remove(filename)
            print(f"Merged and removed {filename}")
        except Exception as e:
            print(f"Error merging {filename}: {e}")

    if merged_any:
        save_progress(global_progress, global_filename)
        print("Global progress updated.")


def main():
    parser = argparse.ArgumentParser(description="Sliced Bulk Outreach Campaign Manager (.env configured)")
    parser.add_argument("--sender-index", type=int, default=1, help="1-based sender index from .env (default: 1)")
    parser.add_argument("--start-idx", type=int, default=0, help="Start index (inclusive) of target slice")
    parser.add_argument("--end-idx", type=int, default=None, help="End index (exclusive) of target slice")
    parser.add_argument("--worker", type=int, default=None, help="Worker ID")
    parser.add_argument("--total-workers", type=int, default=None, help="Total workers count")
    parser.add_argument("--min-delay", type=int, default=1, help="Minimum delay between emails")
    parser.add_argument("--max-delay", type=int, default=2, help="Maximum delay between emails")
    parser.add_argument("--docx-path", type=str, default=None, help="Email list path (defaults to WORD_FILE_PATHS[0])")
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
    global_progress_file = f"progress_p2_{account_tag}.json"

    if args.dry_run:
        merge_worker_progress(account_tag)
        if not args.docx_path and not config["word_files"]:
            sys.exit(0)

    list_path = args.docx_path or (config["word_files"][0] if config["word_files"] else "")
    if not list_path or not os.path.exists(list_path):
        print(f"Error: Provide --docx-path or set WORD_FILE_PATHS in .env (got: {list_path})")
        sys.exit(1)

    all_emails = extract_emails_from_file(list_path)
    unique_emails = list(dict.fromkeys(all_emails))
    target_emails = unique_emails[args.start_idx : args.end_idx]

    global_progress = load_progress(global_progress_file)
    pending_in_slice = [e for e in target_emails if e not in set(global_progress["sent_emails"])]

    if args.worker is not None and args.total_workers is not None:
        pending_in_slice = [e for i, e in enumerate(pending_in_slice) if i % args.total_workers == args.worker]
        progress_file = f"progress_p2_{account_tag}_worker_{args.worker}.json"
        worker_desc = f"[Worker {args.worker} of {args.total_workers}]"
        time.sleep(args.worker * 4.0)
    else:
        progress_file = global_progress_file
        worker_desc = "[Single Worker]"

    progress = load_progress(progress_file)
    pending_emails = [e for e in pending_in_slice if e not in set(progress["sent_emails"])]

    print("==================================================")
    print("         Sliced Bulk Outreach Tool")
    print("==================================================")
    print(f"Account:   {sender_email}")
    print(f"Partition: {worker_desc}")
    print(f"Pending:   {len(pending_emails)}")
    print(f"Mode:      {'EXECUTE' if args.execute else 'DRY-RUN'}")

    if not pending_emails:
        print("\nAll emails in this partition have already been sent!")
        sys.exit(0)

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

    if not args.execute:
        print("\n*** DRY-RUN PREVIEW (First 3 recipients) ***")
        for j, addr in enumerate(pending_emails[:3], 1):
            print(f"  [{j}/{len(pending_emails)}] {addr} | Subject: {subject}")
        print("\nDry-run completed. Run with --execute to start mailing.")
        sys.exit(0)

    resume_path = config["resume_path"]
    if resume_path and not os.path.exists(resume_path):
        print(f"Warning: Resume path not found ({resume_path}). Sending without attachment.")
        resume_path = ""

    server = None
    sent_this_session = 0
    try:
        for idx, recipient in enumerate(pending_emails, 1):
            print(f"[{idx}/{len(pending_emails)}] Sending to {recipient} from {sender_email}...", end="", flush=True)
            try:
                if server is None:
                    server = smtplib.SMTP_SSL(config["smtp_host"], config["smtp_port"])
                    server.login(sender_email, sender_password)

                msg = build_email_message(
                    sender_email=sender_email,
                    sender_name=config["sender_name"],
                    to_header=recipient,
                    subject=subject,
                    plain_body=plain_body,
                    html_body=html_body,
                    resume_path=resume_path,
                )
                server.sendmail(sender_email, [recipient], msg.as_string())
                print(" Success!")

                progress["sent_emails"].append(recipient)
                progress["failed_emails"].pop(recipient, None)
                save_progress(progress, progress_file)
                sent_this_session += 1

                if idx < len(pending_emails):
                    countdown_timer(random.randint(args.min_delay, args.max_delay))
            except Exception as e:
                print(f" Failed! Error: {e}")
                progress["failed_emails"][recipient] = str(e)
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
