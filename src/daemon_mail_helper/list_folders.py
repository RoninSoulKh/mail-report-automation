import imaplib
import os
import ssl

try:
    from dotenv import load_dotenv
    load_dotenv()
except Exception:
    pass

IMAP_SERVER = os.getenv("IMAP_SERVER", "").strip()
IMAP_PORT = int(os.getenv("IMAP_PORT", "993"))
EMAIL_USER = os.getenv("EMAIL_USER", "").strip()
EMAIL_PASS = os.getenv("EMAIL_PASS", "").strip()
SSL_VERIFY = os.getenv("SSL_VERIFY", "false").strip().lower() in {"1","true","yes","y","on"}

def main() -> None:
    if not IMAP_SERVER or not EMAIL_USER or not EMAIL_PASS:
        raise RuntimeError("Set IMAP_SERVER, EMAIL_USER, EMAIL_PASS (see .env.example).")

    if SSL_VERIFY:
        ctx = ssl.create_default_context()
    else:
        ctx = ssl.create_default_context()
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE

    mail = imaplib.IMAP4_SSL(IMAP_SERVER, IMAP_PORT, ssl_context=ctx)
    mail.login(EMAIL_USER, EMAIL_PASS)

    status, folders = mail.list()
    if status != "OK":
        print("Failed to list folders.")
        return

    for folder in folders:
        try:
            print(folder.decode("utf-8"))
        except Exception:
            print(folder.decode("ascii", errors="ignore"))

    mail.logout()

if __name__ == "__main__":
    main()
