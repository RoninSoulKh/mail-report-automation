import imaplib
import email
from email.header import decode_header
import re
import time
import os
import ssl
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook, Workbook

try:
    from dotenv import load_dotenv
    load_dotenv()
except Exception:
    # python-dotenv is optional at runtime; env vars can still be used.
    pass


# ----------------------
# Configuration (ENV)
# ----------------------

def _env_bool(name: str, default: bool = False) -> bool:
    val = os.getenv(name)
    if val is None:
        return default
    return val.strip().lower() in {"1", "true", "yes", "y", "on"}


def _env_int(name: str, default: int) -> int:
    val = os.getenv(name)
    if val is None or not val.strip():
        return default
    try:
        return int(val)
    except ValueError:
        return default


IMAP_SERVER = os.getenv("IMAP_SERVER", "").strip()
IMAP_PORT = _env_int("IMAP_PORT", 993)
EMAIL_USER = os.getenv("EMAIL_USER", "").strip()
EMAIL_PASS = os.getenv("EMAIL_PASS", "").strip()

# e.g. INBOX/&BBAEIg- (folder name can be encoded on the server)
MAIL_FOLDER = os.getenv("MAIL_FOLDER", "INBOX").strip()

# Optional: only process emails where SUBJECT contains this string
SUBJECT_FILTER = os.getenv("SUBJECT_FILTER", "").strip()

# Output
OUTPUT_DIR = os.getenv("OUTPUT_DIR", "Excel").strip()
OUTPUT_FILENAME = os.getenv("OUTPUT_FILENAME", "").strip()  # optional; if empty -> auto by date

# Runtime options
TEST_MODE = _env_bool("TEST_MODE", False)
TEST_COUNT = _env_int("TEST_COUNT", 3)
DELAY_SECONDS = _env_int("DELAY_SECONDS", 1)
SSL_VERIFY = _env_bool("SSL_VERIFY", False)  # keep old behavior (no verify) by default


# --- REGEX PATTERNS ---
REGEX_EIC = r"EIC:(62Z[A-Z0-9]+)"
REGEX_DATE = r"з\s+\d{1,2}:\d{2}(?::\d{2})?[\s\n]+(\d{2}\.\d{2}\.\d{4})"
REGEX_REASON = r"внаслідок\s+[\"«'](.*?)[\"»']"


def clean_header(text: str) -> str:
    decoded_list = decode_header(text or "")
    header_value = ""
    for decoded_string, charset in decoded_list:
        if isinstance(decoded_string, bytes):
            header_value += decoded_string.decode(charset or "utf-8", errors="ignore")
        else:
            header_value += str(decoded_string)
    return header_value


def get_body(msg: email.message.Message) -> str:
    text_content = ""
    if msg.is_multipart():
        for part in msg.walk():
            if part.get_content_type() == "text/plain" and "attachment" not in str(part.get("Content-Disposition")):
                payload = part.get_payload(decode=True) or b""
                try:
                    text_content = payload.decode("utf-8")
                except Exception:
                    text_content = payload.decode("cp1251", errors="ignore")
                break
    else:
        payload = msg.get_payload(decode=True) or b""
        try:
            text_content = payload.decode("utf-8")
        except Exception:
            text_content = payload.decode("cp1251", errors="ignore")
    return text_content


def ensure_excel_file(full_path: Path) -> None:
    """Create an Excel file with headers if it doesn't exist."""
    if full_path.exists():
        return

    wb = Workbook()
    ws = wb.active

    headers = [
        "EIC (Col E)",
        "Заплановане (Col F)",
        "Фактичне відкл (Col G)",
        "Фактичне підкл (Col H)",
        "Причина (Col I)",
    ]
    ws.append(headers)

    ws.column_dimensions["A"].width = 25
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 20
    ws.column_dimensions["E"].width = 60

    wb.save(full_path)


def append_row_to_excel(full_path: Path, row_dict: dict) -> None:
    """Append a single row to the Excel file and save."""
    wb = load_workbook(full_path)
    ws = wb.active

    ws.append([
        row_dict.get("EIC (Col E)"),
        row_dict.get("Заплановане (Col F)"),
        row_dict.get("Фактичне відкл (Col G)"),
        row_dict.get("Фактичне підкл (Col H)"),
        row_dict.get("Причина (Col I)"),
    ])

    wb.save(full_path)


def _validate_config() -> None:
    missing = []
    if not IMAP_SERVER:
        missing.append("IMAP_SERVER")
    if not EMAIL_USER:
        missing.append("EMAIL_USER")
    if not EMAIL_PASS:
        missing.append("EMAIL_PASS")
    if missing:
        raise RuntimeError(
            "Missing required configuration: "
            + ", ".join(missing)
            + ". Create a .env file (see .env.example) or export env vars."
        )


def _default_output_filename() -> str:
    # Format similar to the original script: Звіт_DD.MM.YYYY.xlsx
    return f"Звіт_{datetime.now().strftime('%d.%m.%Y')}.xlsx"


def main() -> None:
    print("--- START ---")

    _validate_config()

    out_dir = Path(OUTPUT_DIR)
    out_dir.mkdir(parents=True, exist_ok=True)

    filename = OUTPUT_FILENAME or _default_output_filename()
    full_path = out_dir / filename

    ensure_excel_file(full_path)

    # 1) CONNECT
    try:
        if SSL_VERIFY:
            ssl_context = ssl.create_default_context()
        else:
            ssl_context = ssl.create_default_context()
            ssl_context.check_hostname = False
            ssl_context.verify_mode = ssl.CERT_NONE

        mail = imaplib.IMAP4_SSL(IMAP_SERVER, IMAP_PORT, ssl_context=ssl_context)
        mail.login(EMAIL_USER, EMAIL_PASS)
        mail.select(MAIL_FOLDER)
        print(f"Connected to {IMAP_SERVER}:{IMAP_PORT} (folder: {MAIL_FOLDER})")
    except Exception as e:
        raise RuntimeError(f"IMAP connection failed: {e}") from e

    # 2) SEARCH UNSEEN
    print("Searching UNSEEN emails...")
    try:
        _, messages = mail.search(None, "UNSEEN")
    except Exception as e:
        mail.logout()
        raise RuntimeError(f"IMAP search failed: {e}") from e

    mail_ids = (messages[0] or b"").split()
    total_unseen = len(mail_ids)

    print(f"Found UNSEEN: {total_unseen}")
    if total_unseen == 0:
        try:
            mail.close()
            mail.logout()
        except Exception:
            pass
        return

    if TEST_MODE:
        count_to_take = min(TEST_COUNT, total_unseen)
        mail_ids = mail_ids[:count_to_take]
        print(f"TEST_MODE: processing first {len(mail_ids)} emails")

    print("-" * 40)
    saved_count = 0

    try:
        for i, mail_id in enumerate(mail_ids):
            time.sleep(DELAY_SECONDS)

            _, msg_data = mail.fetch(mail_id, "(BODY.PEEK[])")
            msg = email.message_from_bytes(msg_data[0][1])
            subject = clean_header(msg.get("Subject"))

            print(f"[{i+1}] {subject[:60]}...", end="")

            if SUBJECT_FILTER and SUBJECT_FILTER not in subject:
                print(" -> SKIP (subject filter)")
                continue

            body = get_body(msg)

            eic_match = re.search(REGEX_EIC, body)
            if not eic_match:
                print(" -> SKIP (no EIC)")
                continue
            eic = eic_match.group(1)

            reason_match = re.search(REGEX_REASON, body, re.DOTALL)
            reason = reason_match.group(1) if reason_match else "Не знайдено"
            reason = re.sub(r"\s+", " ", reason).strip()

            date_match = re.search(REGEX_DATE, body, re.MULTILINE)
            clean_date = date_match.group(1) if date_match else None

            row = {
                "EIC (Col E)": eic,
                "Заплановане (Col F)": None,
                "Фактичне відкл (Col G)": None,
                "Фактичне підкл (Col H)": None,
                "Причина (Col I)": reason,
            }

            subj_lower = subject.lower()
            if "заплановане" in subj_lower:
                row["Заплановане (Col F)"] = clean_date
            elif "фактичне відключення" in subj_lower:
                row["Фактичне відкл (Col G)"] = clean_date
            elif "фактичне підключення" in subj_lower:
                row["Фактичне підкл (Col H)"] = clean_date

            append_row_to_excel(full_path, row)

            # mark as seen
            mail.store(mail_id, "+FLAGS", "\\Seen")

            saved_count += 1
            print(" -> OK (written)")
    except KeyboardInterrupt:
        print("\nStopped by user.")
    finally:
        try:
            mail.close()
            mail.logout()
        except Exception:
            pass

    print("-" * 40)
    print(f"DONE. Rows written: {saved_count}")
    print(f"File: {full_path}")


if __name__ == "__main__":
    main()
