# 📘 MalkiMailer — Multi-account Batch Email Sender

Lightweight Python scripts for sending batch emails and rotating between multiple sender accounts. The tools are built for small automation workflows and use CSV/XLSX recipient lists with resumable logs.

---

## Table of contents

- [Overview](#overview)
- [Features](#features)
- [Quick start](#quick-start-windows-powershell)
- [Configuration](#configuration)
- [Scripts](#scripts-at-project-root)
- [Logs](#logs)
- [Rotation behavior](#rotation-behavior)
- [Troubleshooting](#troubleshooting)
- [Next steps](#next-steps-suggested)
- [Future improvements](#future-improvements)
- [Author](#author)

## Overview

MalkiMailer automates batch email sending and rotates accounts to reduce the chance of hitting per-account sending limits. It detects the email column in Excel files, logs every send, and resumes from the last known position if interrupted.

## Features

- Multi-account rotation (round-robin)
- Batch sending (configurable batch size)
- Auto-detection of the email column in Excel (.xlsx)
- Resumable sending via `send_log.csv`
- Basic retry and error handling
- Logs all sends and failures

## Quick start (Windows PowerShell)

1. Create and activate a virtual environment:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

2. Install dependencies (add packages to `requirements.txt` if you maintain one):

```powershell
pip install pandas openpyxl
```

3. Set environment variables for the SMTP account(s) used by your script (example):

```powershell
# per-session example (do not store secrets in repo)
$env:SMTP_HOST = "smtp.gmail.com"
$env:SMTP_PORT = "587"
$env:SMTP_USER = "you@example.com"
$env:SMTP_PASS = "app-password"
$env:FROM_EMAIL = "you@example.com"
$env:RECIPIENTS_FILE = "recipients.xlsx"
$env:BATCH_SIZE = "10"
$env:DELAY_SECONDS = "1"
```

4. Run a script (choose the variant you want):

```powershell
python .\emails_sender_1.py
# or
python .\emails_sender.py
```

If scripts accept CLI args, check the top of the file for usage or run `--help` if `argparse` is used.

## Configuration

These scripts commonly use environment variables or simple constants inside the files. Typical settings:

- `SMTP_HOST`, `SMTP_PORT`, `SMTP_USER`, `SMTP_PASS` — SMTP connection
- `FROM_EMAIL` — From address
- `RECIPIENTS_FILE` — Path to recipient `.xlsx` or `.csv`
- `BATCH_SIZE` — Number of messages per account before rotating
- `DELAY_SECONDS` — Delay between sends or batches
- `LOG_FILE` — Path to `send_log.csv` (defaults used in repo)

Consider creating a `.env.example` (do NOT commit real secrets) and use `python-dotenv` if you want nicer env handling.

## Scripts (at project root)

Short descriptions for each script (open the file to read full behavior and options):

- `batch_emails.py` — Batch sender that reads an Excel file, groups recipients into batches (1 To + BCCs), and rotates through configured sender accounts.
- `batches_emails_time.py` — Timed batch sender with per-batch delays and basic progress output; useful when spacing batches to respect rate limits.
- `emails_rotate.py` — Per-message rotation script: sends messages one-by-one with short delays and rotates sender accounts after configured batch sizes.
- `emails_sender.py` — Primary/alternate sender (check top-of-file for specific config or CLI args); typically the main entrypoint in some workflows.
- `emails_sender_1.py` — Alternate sender implementation; may contain variant behavior or parameters for different sending patterns.
- `rotate_send_one.py` — A rotation strategy implementation (variant 1); inspects recipient list and rotates senders per configured rules.
- `rotate_send_two.py` — Another rotation strategy (variant 2) with slightly different timing or batching.
- `rotate_send_with_batch_counter.py` — Rotation that tracks batch counters and may persist position between runs for resumability.

Open each script to confirm how it expects configuration (environment variables vs CLI args) and any additional dependencies.

## Logs

- `send_log.csv` — Append-only log of sent messages. Used to avoid duplicates and to resume sending.
- `usage_log.csv` — High-level usage metrics (optional)

Do not delete logs unless you intentionally want to reset progress; deleting `send_log.csv` will make the scripts treat all recipients as unsent.

## Rotation behavior

Rotation is typically implemented as round-robin across configured accounts. For example, with three accounts and `BATCH_SIZE=10`:

- Batch 1 → Account A
- Batch 2 → Account B
- Batch 3 → Account C
- Then loop back to Account A

Logic in each script may vary; inspect the rotation implementation in `emails_rotate.py` or the rotate variants.

## Troubleshooting

- **SMTPAuthenticationError** — Ensure 2-Step Verification is enabled and use an App Password for Gmail.
- **Network/timeouts** — Check connectivity; scripts include simple retry logic.
- **Gmail limits** — Reduce `BATCH_SIZE`, increase `DELAY_SECONDS`, or add more accounts.
- **Excel issues** — Use `.xlsx` files (openpyxl is used). Make sure the recipients file contains a valid email column.

## Safety and best practices

- Only send to recipients who opted in. Respect anti-spam laws and provider policies.
- Never commit plain-text credentials. Use environment variables or a secrets manager.
- Test with a small subset before sending large batches.

## Next steps (suggested)

- Add a `requirements.txt` generated from imports.
- Add a `.env.example` file (no secrets) and optionally integrate `python-dotenv`.
- Add small unit tests for parsing/logging behavior.
- Add a LICENSE file (MIT is a common choice).

## Contributing

Contributions welcome. Open issues describing bugs or feature requests, and submit PRs with tests where appropriate.

## License

Add a `LICENSE` file to specify terms (not included by default).

---

If you want, I can also:

- create `.env.example` for the repo
- generate a `requirements.txt` by scanning imports
- extract per-script usage/help text into this README

Tell me which one you'd like next.

## Future improvements

- Add HTML template support
- Include attachments and images
- Add custom email personalization (e.g., Dear [Name])
- Create a GUI version using Tkinter or PyQt
- Add error-specific retry mechanism

## Author

- Developed by: Malki Aman
- Project name: MalkiMailer
- Version: 1.0.0
- License: Personal / Non-commercial Use (add a `LICENSE` file to clarify)
- Languages used: Python, pandas, openpyxl
