"""Bulk email automation script for sending a single template to extracted email lists."""

import argparse
import glob
import os
import random
import smtplib
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed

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

PROGRESS_FILE = "progress.json"
PRINT_LOCK = threading.Lock()


def merge_worker_progress():
    """Merge any progress_worker_*.json files into progress.json and clean them up."""
    global_progress = load_progress(PROGRESS_FILE)
    worker_files = glob.glob("progress_worker_*.json")
    if not worker_files:
        return

    print(f"\nFound {len(worker_files)} worker progress files. Merging into {PROGRESS_FILE}...")
    merged_any = False

    for filename in worker_files:
        try:
            worker_data = load_progress(filename)
            for addr in worker_data.get("sent_emails", []):
                if addr not in global_progress["sent_emails"]:
                    global_progress["sent_emails"].append(addr)
                    global_progress["failed_emails"].pop(addr, None)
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
        save_progress(global_progress, PROGRESS_FILE)
        print("Global progress file updated.")


def send_sender_assignments(
    sender_assignments,
    subject,
    plain_body,
    html_body,
    config,
    progress_filename,
    worker_label="",
    use_countdown=True,
):
    """Send emails for each assigned sender batch and persist progress."""
    progress = load_progress(progress_filename)
    sent_this_session = 0
    prefix = f"{worker_label} " if worker_label else ""

    try:
        for s_idx, assign in enumerate(sender_assignments, 1):
            sender = assign["sender"]
            emails = assign["emails"]
            if not emails:
                continue

            with PRINT_LOCK:
                print(f"\n{prefix}Starting batch for {sender['email']} ({len(emails)} emails)")

            for idx, recipient in enumerate(emails, 1):
                server = None
                try:
                    server = smtplib.SMTP_SSL(config["smtp_host"], config["smtp_port"])
                    server.login(sender["email"], sender["password"])

                    msg = build_email_message(
                        sender_email=sender["email"],
                        sender_name=config["sender_name"],
                        to_header=recipient,
                        subject=subject,
                        plain_body=plain_body,
                        html_body=html_body,
                        resume_path=config["resume_path"],
                    )
                    server.sendmail(sender["email"], [recipient], msg.as_string())

                    try:
                        server.quit()
                    except Exception:
                        pass

                    with PRINT_LOCK:
                        print(f"{prefix}[{idx}/{len(emails)}] Sent to {recipient} from {sender['email']}")

                    progress["sent_emails"].append(recipient)
                    progress["failed_emails"].pop(recipient, None)
                    save_progress(progress, progress_filename)
                    sent_this_session += 1

                    is_last_overall = s_idx == len(sender_assignments) and idx == len(emails)
                    remaining_in_later = sum(len(a["emails"]) for a in sender_assignments[s_idx:])
                    if not is_last_overall and (idx < len(emails) or remaining_in_later > 0):
                        delay = random.randint(config["min_delay"], max(config["min_delay"], config["max_delay"]))
                        if use_countdown:
                            countdown_timer(delay)
                        else:
                            time.sleep(delay)

                except Exception as e:
                    with PRINT_LOCK:
                        print(f"{prefix}[{idx}/{len(emails)}] Failed {recipient}: {e}")
                    progress["failed_emails"][recipient] = str(e)
                    save_progress(progress, progress_filename)

                    if server:
                        try:
                            server.quit()
                        except Exception:
                            pass

                    if isinstance(e, smtplib.SMTPAuthenticationError):
                        with PRINT_LOCK:
                            print(f"{prefix}Critical SMTP auth error for {sender['email']}. Skipping batch.")
                        break
                    time.sleep(5)

    except KeyboardInterrupt:
        print(f"\n{prefix}Execution interrupted by user (Ctrl+C). Progress saved.")

    return sent_this_session, progress


def partition_for_senders(emails, senders, emails_per_sender):
    """Assign consecutive email slices to configured sender accounts."""
    assignments = []
    current_idx = 0
    for sender in senders:
        assigned = emails[current_idx : current_idx + emails_per_sender]
        assignments.append({"sender": sender, "emails": assigned})
        current_idx += len(assigned)
    return assignments


def main():
    parser = argparse.ArgumentParser(description="Bulk Email Automation Script")
    parser.add_argument("--dry-run", action="store_true", help="Preview extraction and assignments without sending")
    parser.add_argument("--yes", action="store_true", help="Skip confirmation prompt and start sending immediately")
    parser.add_argument("--limit", type=int, default=None, help="Override MAX_EMAILS_PER_RUN (0 for unlimited)")
    parser.add_argument("--workers", type=int, default=None, help="Run N parallel worker threads in a single command")
    parser.add_argument("--worker", type=int, default=None, help="Manual Worker ID (0 to total-workers - 1)")
    parser.add_argument("--total-workers", type=int, default=None, help="Total manual workers")
    args = parser.parse_args()

    print("==================================================")
    print("           Bulk Email Automation Tool             ")
    print("==================================================")

    config = load_env_config()

    if not config["senders"]:
        print("Error: No senders configured. Set GMAIL_EMAIL_1 and GMAIL_APP_PASSWORD_1 in .env")
        sys.exit(1)

    for s_idx, sender in enumerate(config["senders"], 1):
        if not sender["email"]:
            print(f"Error: GMAIL_EMAIL_{s_idx} is empty")
            sys.exit(1)
        if not args.dry_run and not sender["password"]:
            print(f"Error: GMAIL_APP_PASSWORD_{s_idx} is not set for {sender['email']}")
            sys.exit(1)

    if not config["word_files"]:
        print("Error: WORD_FILE_PATHS is not set or empty in .env")
        sys.exit(1)

    if not os.path.exists(config["subject_path"]):
        print(f"Error: Subject file not found at: {config['subject_path']}")
        sys.exit(1)
    if not os.path.exists(config["body_path"]):
        print(f"Error: Body file not found at: {config['body_path']}")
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

    print(f'Loaded Subject: "{subject}"')
    print(f"Loaded Body: {len(raw_body)} characters")
    if signature_text:
        print(f"Loaded Signature: {config['signature_path']}")

    if config["resume_path"]:
        if not os.path.exists(config["resume_path"]):
            if args.dry_run:
                print(f"Warning: Resume file not found at {config['resume_path']} (ignored for dry-run)")
                config["resume_path"] = ""
            else:
                print(f"Error: Resume file not found at: {config['resume_path']}")
                sys.exit(1)
        else:
            print(f"Loaded Resume: {os.path.basename(config['resume_path'])}")
    else:
        print("Resume: None (sending without attachment)")

    all_emails = []
    for doc_path in config["word_files"]:
        print(f"Extracting emails from: {doc_path}...")
        extracted = extract_emails_from_file(doc_path)
        print(f" -> Found {len(extracted)} email addresses in this file.")
        all_emails.extend(extracted)

    unique_emails = list(dict.fromkeys(all_emails))

    if args.worker is None or args.total_workers is None:
        merge_worker_progress()

    print(f"\nTotal unique email addresses extracted: {len(unique_emails)}")
    if not unique_emails:
        print("No emails found to process. Exiting.")
        sys.exit(0)

    global_progress = load_progress(PROGRESS_FILE)
    global_sent_set = set(global_progress["sent_emails"])
    global_pending = [e for e in unique_emails if e not in global_sent_set]

    max_per_run = config["max_emails_per_run"] if args.limit is None else args.limit
    if max_per_run > 0 and len(global_pending) > max_per_run:
        print(f"\nLimiting campaign to the next {max_per_run} unsent emails.")
        global_pending = global_pending[:max_per_run]

    if args.worker is not None and args.total_workers is not None:
        if args.worker < 0 or args.worker >= args.total_workers:
            print(f"Error: --worker must be between 0 and {args.total_workers - 1}")
            sys.exit(1)
        partitioned = [e for i, e in enumerate(global_pending) if i % args.total_workers == args.worker]
        progress_filename = f"progress_worker_{args.worker}.json"
        print(f"\n[Worker {args.worker} of {args.total_workers}] Managing partition of {len(partitioned)} emails.")
        worker_progress = load_progress(progress_filename)
        pending_emails = [e for e in partitioned if e not in set(worker_progress["sent_emails"])]
    else:
        progress_filename = PROGRESS_FILE
        pending_emails = global_pending

    print(f"Remaining pending emails: {len(pending_emails)}")
    if not pending_emails:
        print("\nAll pending emails have already been sent!")
        sys.exit(0)

    # Built-in multi-threaded parallel mode
    if args.workers and args.workers > 1 and args.worker is None:
        num_workers = min(args.workers, len(pending_emails))
        worker_chunks = [pending_emails[i::num_workers] for i in range(num_workers)]
        per_worker_cap = max(1, config["emails_per_sender"] // num_workers)
        total_assignable = sum(
            min(len(chunk), per_worker_cap * len(config["senders"])) for chunk in worker_chunks
        )

        print(f"\nParallel mode: {num_workers} worker threads (~{per_worker_cap} emails/sender/worker).")
        if args.dry_run:
            print("\n*** DRY-RUN MODE: Simulating parallel sending ***")
            for w_id, chunk in enumerate(worker_chunks):
                print(f"  Worker {w_id}: {len(chunk)} emails (first 3: {chunk[:3]})")
            sys.exit(0)

        if not args.yes:
            confirm = input(f"\nSend up to {total_assignable} emails across {num_workers} workers? (y/N): ")
            if confirm.lower() != "y":
                print("Sending cancelled.")
                sys.exit(0)

        total_sent = 0
        with ThreadPoolExecutor(max_workers=num_workers) as executor:
            futures = []
            for w_id, chunk in enumerate(worker_chunks):
                assignments = partition_for_senders(chunk, config["senders"], per_worker_cap)
                futures.append(
                    executor.submit(
                        send_sender_assignments,
                        assignments,
                        subject,
                        plain_body,
                        html_body,
                        config,
                        f"progress_worker_{w_id}.json",
                        f"[Worker {w_id}]",
                        False,
                    )
                )
            for fut in as_completed(futures):
                sent_count, _ = fut.result()
                total_sent += sent_count

        merge_worker_progress()
        final_progress = load_progress(PROGRESS_FILE)
        print("\nSession Summary:")
        print(f"- Emails sent this session: {total_sent}")
        print(f"- Total sent overall: {len(final_progress['sent_emails'])}")
        print(f"- Total failed overall: {len(final_progress['failed_emails'])}")
        print("==================================================")
        return

    # Single-process (or manual --worker) mode
    sender_assignments = partition_for_senders(pending_emails, config["senders"], config["emails_per_sender"])
    total_assigned = sum(len(a["emails"]) for a in sender_assignments)

    print("\nSender Assignments:")
    for i, assign in enumerate(sender_assignments, 1):
        print(f"  Sender {i}: {assign['sender']['email']} -> Assigned {len(assign['emails'])} emails")

    if args.dry_run:
        print("\n*** DRY-RUN MODE: Simulating sending process ***")
        for i, assign in enumerate(sender_assignments, 1):
            emails = assign["emails"]
            print(f"\n--- SENDER {i}: {assign['sender']['email']} (Would send {len(emails)} emails) ---")
            for j, addr in enumerate(emails[:5], 1):
                print(f"  [{j}/{len(emails)}] Would send email to: {addr}")
            if len(emails) > 5:
                print(f"  ... and {len(emails) - 5} more.")
        print("\nDry-run completed successfully. Run without --dry-run to start sending emails.")
        sys.exit(0)

    if not args.yes:
        confirm = input(
            f"\nAre you sure you want to start sending {total_assigned} emails from {len(config['senders'])} account(s)? (y/N): "
        )
        if confirm.lower() != "y":
            print("Sending cancelled.")
            sys.exit(0)

    sent_this_session, progress = send_sender_assignments(
        sender_assignments,
        subject,
        plain_body,
        html_body,
        config,
        progress_filename,
        use_countdown=True,
    )

    print("\nSession Summary:")
    print(f"- Emails sent this session: {sent_this_session}")
    print(f"- Total sent in progress: {len(progress['sent_emails'])}")
    print(f"- Total failed overall: {len(progress['failed_emails'])}")
    print("==================================================")


if __name__ == "__main__":
    main()
