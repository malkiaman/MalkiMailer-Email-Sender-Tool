# rotate_send.py (rotating sender version with usage persistence)
import pandas as pd
import smtplib
import time
import os
from email.message import EmailMessage

# === CONFIG ===
EXCEL_PATH = "your_emails.xlsx"
SHEET_NAME = "Sheet1"
EMAIL_COLUMN = "email"

BATCH_SIZE = 10
MAX_BATCHES_PER_ACCOUNT = 10
DELAY_BETWEEN_MESSAGES = 1
DELAY_BETWEEN_ACCOUNTS = 20  # seconds
LOG_FILE = "send_log.csv"
USAGE_LOG = "usage_log.csv"   # new file to track batch limits

SENDERS = [
    {"email": "example1@gmail.com", "app_password": "password1"},
    {"email": "example2@gmail.com", "app_password": "password2"},
    {"email": "example3@gmail.com", "app_password": "password3"},

    # add more as needed
]

SUBJECT = "Quick Connection"
BODY = "How are you?"

SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587
# === END CONFIG ===


# ---------- Helper functions ----------
def load_emails(path, col, sheet=None):
    if not os.path.exists(path):
        raise FileNotFoundError(f"Excel file not found at {path}")
    df = pd.read_excel(path, sheet_name=sheet)
    if isinstance(df, dict):
        df = list(df.values())[0]
    df.columns = [c.strip().lower() for c in df.columns]
    if col.lower() not in df.columns:
        raise ValueError(f"Column '{col}' not found in Excel sheet.")
    return df[col.lower()].dropna().astype(str).tolist()


def load_log():
    return pd.read_csv(LOG_FILE) if os.path.exists(LOG_FILE) else pd.DataFrame(columns=["email", "status", "sender"])


def save_log(df):
    df.to_csv(LOG_FILE, index=False)


def load_usage():
    if os.path.exists(USAGE_LOG):
        return pd.read_csv(USAGE_LOG).set_index("sender")["batches_sent"].to_dict()
    else:
        return {}


def save_usage(sender_usage):
    df = pd.DataFrame([
        {"sender": sender, "batches_sent": count}
        for sender, count in sender_usage.items()
    ])
    df.to_csv(USAGE_LOG, index=False)


def send_batch(sender_email, sender_pw, batch):
    msg = EmailMessage()
    msg["From"] = sender_email
    msg["To"] = batch[0]
    msg["BCC"] = ", ".join(batch[1:])
    msg["Subject"] = SUBJECT
    msg.set_content(BODY)
    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT, timeout=30) as smtp:
        smtp.starttls()
        smtp.login(sender_email, sender_pw)
        smtp.send_message(msg)


# ---------- Main Program ----------
def main():
    try:
        emails = load_emails(EXCEL_PATH, EMAIL_COLUMN, SHEET_NAME)
    except Exception as e:
        print(f"Error loading emails: {e}")
        return

    log_df = load_log()
    sender_usage = load_usage()

    # initialize any new senders
    for s in SENDERS:
        if s["email"] not in sender_usage:
            sender_usage[s["email"]] = 0

    sent_emails = set(log_df.loc[log_df["status"] == "sent", "email"].tolist())
    remaining_emails = [e for e in emails if e not in sent_emails]

    total_emails = len(emails)
    total_batches = (len(remaining_emails) + BATCH_SIZE - 1) // BATCH_SIZE

    print(f"Total emails: {total_emails}")
    print(f"Already sent (from log): {len(sent_emails)}")
    print(f"Remaining to send: {len(remaining_emails)}\n")

    sent_count = len(sent_emails)
    failed_emails = []
    sender_index = 0
    batch_num = 0

    while remaining_emails:
        batch = remaining_emails[:BATCH_SIZE]
        remaining_emails = remaining_emails[BATCH_SIZE:]
        batch_num += 1

        # find next available sender that hasn't hit limit
        start_index = sender_index
        while sender_usage[SENDERS[sender_index]["email"]] >= MAX_BATCHES_PER_ACCOUNT:
            sender_index = (sender_index + 1) % len(SENDERS)
            if sender_index == start_index:
                print("⚠️ All sender accounts reached their 10-batch limit. Stopping.")
                remaining_emails = batch + remaining_emails
                break
        else:
            sender = SENDERS[sender_index]
            sender_email = sender["email"]
            sender_pw = sender["app_password"]

            print(
                f"[Batch {batch_num}/{total_batches}] Sending from {sender_email} "
                f"({len(batch)} emails)... [Batch {sender_usage[sender_email] + 1}/{MAX_BATCHES_PER_ACCOUNT} for this account]"
            )

            try:
                send_batch(sender_email, sender_pw, batch)
                sender_usage[sender_email] += 1
                sent_count += len(batch)

                for e in batch:
                    log_df.loc[len(log_df)] = [e, "sent", sender_email]
                save_log(log_df)
                save_usage(sender_usage)

                print(f"   ✓ Batch {batch_num} sent successfully ({sent_count}/{total_emails} total)\n")

            except smtplib.SMTPAuthenticationError:
                print(f"   ✗ Login failed for {sender_email}. Skipping this sender.")
                failed_emails.extend(batch)

            except Exception as e:
                print(f"   ✗ Error sending batch {batch_num}: {e}")
                failed_emails.extend(batch)

            sender_index = (sender_index + 1) % len(SENDERS)
            time.sleep(DELAY_BETWEEN_ACCOUNTS)

    # Retry failed emails
    if failed_emails:
        print("\nRetrying failed emails...\n")
        for email in failed_emails:
            for sender in SENDERS:
                if sender_usage[sender["email"]] < MAX_BATCHES_PER_ACCOUNT:
                    try:
                        send_batch(sender["email"], sender["app_password"], [email])
                        sender_usage[sender["email"]] += 1
                        log_df.loc[len(log_df)] = [email, "sent", sender["email"]]
                        save_log(log_df)
                        save_usage(sender_usage)
                        print(f"   ✓ Retried {email} via {sender['email']}")
                        break
                    except Exception:
                        continue
        print("\nRetry phase completed.\n")

    # Final summary
    sent_emails_final = log_df.loc[log_df["status"] == "sent", "email"].tolist()
    remaining_final = [e for e in emails if e not in sent_emails_final]

    print("\n=== FINAL SUMMARY ===")
    print(f"Total emails in file: {total_emails}")
    print(f"Sent successfully: {len(sent_emails_final)}")
    print(f"Remaining unsent: {len(remaining_final)}")

    if remaining_final:
        print("\nUnsent emails:")
        for e in remaining_final:
            print(" -", e)
    else:
        print("\nAll emails sent successfully!")

    save_log(log_df)
    save_usage(sender_usage)
    print("\n✅ Operation completed. Logs saved as send_log.csv and usage_log.csv")


if __name__ == "__main__":
    main()
