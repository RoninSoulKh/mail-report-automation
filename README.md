# mail-report-automation

A small Python utility that reads **unseen** emails from an IMAP mailbox, extracts a few fields from the message body (via regex), and appends them into an Excel report (`.xlsx`).

This repo contains **no real emails, reports, credentials, or company-specific data**. You configure access via a local `.env` file.

## What it does

- Connects to IMAP (SSL)
- Selects a mailbox folder
- Searches for `UNSEEN` emails
- Parses:
  - `EIC:...` code
  - date (dd.mm.yyyy) from message text
  - “reason” text inside quotes after a keyword
- Appends a row into an Excel file
- Marks processed emails as `\Seen`

## Quick start

1) Create and activate a virtual environment (recommended)

2) Install dependencies

```bash
pip install -r requirements.txt
```

3) Create a `.env` file from the example

```bash
cp .env.example .env
```

Fill in your IMAP settings (`IMAP_SERVER`, `EMAIL_USER`, `EMAIL_PASS`, etc.).

4) Run

```bash
python run.py
```

The report will be saved into the folder defined by `OUTPUT_DIR` (default: `Excel/`).

## Optional tools

List folders on the server (helps to find the exact folder name):

```bash
python -m src.{mail.name}_mail_helper.list_folders
```

## Notes

- If `SUBJECT_FILTER` is set, only emails whose **Subject contains that substring** will be processed.
- By default `SSL_VERIFY=false` to match the original script behavior. If your server has a valid TLS certificate, set it to `true`.

## License

MIT (you can change it if you want).
