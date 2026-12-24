import csv
import mimetypes
import os
import re
import smtplib
import ssl
import time
from datetime import datetime
from email.message import EmailMessage
from email.utils import formataddr
from pathlib import Path

# =====================  SETTINGS: change these  =====================
MODE = "preview"       # "preview" = write a text file showing what would be sent, send nothing
                       # "test"    = send ONLY to yourself, subject starts with [TEST]
                       # "send"    = send to everyone below

FOLDER     = Path(r"D:\JN\Monthly_Report\Reports")   # the script lists the files in this folder and you pick one
FILE_TYPES = None                     # None = show all files, or e.g. [".xlsx", ".pdf"]
FILE_NAME  = None                     # e.g. "Sales_Report_2026-12-15.xlsx" skips the menu and sends that file

TO  = ["madhusudanvermavns123@gmail.com"]         # replace with real addresses
CC  = ["madhusudanverma27@gmail.com"]
BCC = []

SENDER_NAME = "Madhusudan Verma"             # name people see in "From"
SUBJECT     = "File: {filename}"
MESSAGE     = """Hi,

Please find the file "{filename}" attached.

Regards,
{sender}"""

CONFIRM_BEFORE_SEND = True            # asks "Send? (y/n)" before a real send
MAX_SIZE_MB = 18                      # Gmail's limit is 25 MB (email adds ~33% overhead)
MAX_LIST    = 30                      # how many files the menu shows (newest first)
RETRIES     = 3
SMTP_HOST   = "smtp.gmail.com"
SMTP_PORT   = 587                     # 587 = STARTTLS (works on most networks), 465 = SSL
# Your Gmail address and app password are read from the .env file next to this script
# ====================================================================

HERE         = Path(__file__).resolve().parent
ENV_FILE     = HERE / ".env"
PREVIEW_FILE = HERE / "email_preview.txt"
LOG_FILE     = HERE / "sent_log.csv"
EMAIL_RE     = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
BLOCKED      = {".exe", ".bat", ".cmd", ".com", ".cpl", ".dll", ".jar", ".js", ".msi", ".scr", ".vbs", ".ps1"}  # Gmail rejects these


def fail(msg):
    raise SystemExit(f"\nERROR: {msg}")


def load_env():
    if ENV_FILE.exists():
        for line in ENV_FILE.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                key, value = line.split("=", 1)
                os.environ.setdefault(key.strip(), value.strip().strip('"').strip("'"))


def size_text(num_bytes):
    return f"{num_bytes / 1024:.0f} KB" if num_bytes < 1024 * 1024 else f"{num_bytes / 1024 / 1024:.1f} MB"


def pick_file():
    if not FOLDER.exists():
        fail(f"Folder not found: {FOLDER}")
    if FILE_NAME:
        chosen = FOLDER / FILE_NAME
        if not chosen.is_file():
            fail(f"File not found: {chosen}")
        return chosen

    files = [f for f in FOLDER.iterdir()
             if f.is_file() and not f.name.startswith(("~$", "."))
             and (FILE_TYPES is None or f.suffix.lower() in [t.lower() for t in FILE_TYPES])]
    if not files:
        fail(f"No files to show in {FOLDER}" + (f" matching {FILE_TYPES}" if FILE_TYPES else ""))
    files.sort(key=lambda f: f.stat().st_mtime, reverse=True)
    shown = files[:MAX_LIST]

    print(f"Files in {FOLDER} (newest first):\n")
    for i, f in enumerate(shown, start=1):
        modified = datetime.fromtimestamp(f.stat().st_mtime).strftime("%d %b %Y %H:%M")
        print(f"  {i:>2}. {f.name}   [{size_text(f.stat().st_size)}, {modified}]")
    if len(files) > len(shown):
        print(f"\n  (showing the newest {len(shown)} of {len(files)} files)")

    while True:
        choice = input(f"\nType the number of the file to send (1-{len(shown)}), or q to quit: ").strip().lower()
        if choice == "q":
            raise SystemExit("Cancelled.")
        if choice.isdigit() and 1 <= int(choice) <= len(shown):
            return shown[int(choice) - 1]
        print("  Not a valid number, try again.")


def check_file(path):
    if path.suffix.lower() in BLOCKED:
        fail(f"Gmail blocks '{path.suffix}' files. Put it in a .zip first (and not password-protected), or share a link.")
    size = path.stat().st_size / 1024 / 1024
    if size > MAX_SIZE_MB:
        fail(f"{path.name} is {size:.1f} MB (limit {MAX_SIZE_MB} MB). Share it through Google Drive or a link instead.")


def check_addresses(label, addresses):
    bad = [a for a in addresses if not EMAIL_RE.match(a)]
    if bad:
        fail(f"{label} has invalid address(es): {bad}")


def log_row(status, recipients, path, note=""):
    new = not LOG_FILE.exists()
    with open(LOG_FILE, "a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["time", "status", "recipients", "file", "size_mb", "note"])
        w.writerow([datetime.now().strftime("%Y-%m-%d %H:%M:%S"), status, "; ".join(recipients),
                    path.name, f"{path.stat().st_size / 1024 / 1024:.2f}", note])


def send(msg, recipients, address, password, path):
    context = ssl.create_default_context()
    last = None
    for attempt in range(1, RETRIES + 1):
        try:
            print(f"Sending (attempt {attempt}/{RETRIES}) ...")
            if SMTP_PORT == 465:
                server = smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT, context=context, timeout=60)
            else:
                server = smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=60)
                server.ehlo(); server.starttls(context=context); server.ehlo()
            with server:
                server.login(address, password)
                refused = server.send_message(msg, to_addrs=recipients)   # BCC people get it but are not in the headers
            return refused or {}
        except smtplib.SMTPAuthenticationError:
            log_row("FAILED", recipients, path, "login rejected")
            fail("Gmail rejected the login. Use the 16-character APP PASSWORD (not your normal password) in .env.")
        except smtplib.SMTPRecipientsRefused as exc:
            log_row("FAILED", recipients, path, "recipient refused")
            fail(f"Gmail refused these recipients: {list(exc.recipients)}")
        except (smtplib.SMTPException, OSError) as exc:
            last = exc
            print(f"  Failed: {exc}")
            if attempt < RETRIES:
                time.sleep(5 * attempt)
    log_row("FAILED", recipients, path, str(last))
    other = 587 if SMTP_PORT == 465 else 465
    fail(f"Could not send after {RETRIES} attempts: {last}\n"
         f"Port {SMTP_PORT} may be blocked by your network or antivirus. Try SMTP_PORT = {other}.")


def main():
    mode = MODE.strip().lower()
    if mode not in ("preview", "test", "send"):
        fail('MODE must be "preview", "test" or "send"')
    print({"preview": "Mode: PREVIEW (nothing will be sent)",
           "test": "Mode: TEST (sends only to yourself)",
           "send": "Mode: SEND (real recipients!)"}[mode] + "\n")

    load_env()
    address = os.environ.get("GMAIL_ADDRESS", "").strip()
    password = os.environ.get("GMAIL_APP_PASSWORD", "").replace(" ", "")
    if mode != "preview" and not (address and password):
        fail("Missing GMAIL_ADDRESS or GMAIL_APP_PASSWORD in the .env file next to this script.")

    check_addresses("TO", TO); check_addresses("CC", CC); check_addresses("BCC", BCC)
    to, cc, bcc = list(TO), list(CC), list(BCC)
    if mode == "send":
        if not to:
            fail("TO is empty.")
        if any(a.lower().endswith("@example.com") for a in to + cc + bcc):
            fail("Replace the placeholder @example.com address(es) in TO/CC/BCC first.")

    path = pick_file()
    check_file(path)

    subject = SUBJECT.format(filename=path.name)
    body = MESSAGE.format(filename=path.name, sender=SENDER_NAME)
    if mode == "test":
        to, cc, bcc, subject = [address], [], [], "[TEST] " + subject
    recipients = to + cc + bcc
    sender = formataddr((SENDER_NAME, address or "your.name@gmail.com"))

    msg = EmailMessage()
    msg["From"], msg["To"], msg["Subject"] = sender, ", ".join(to), subject
    if cc:
        msg["Cc"] = ", ".join(cc)
    msg.set_content(body)
    kind = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
    maintype, subtype = kind.split("/", 1)
    msg.add_attachment(path.read_bytes(), maintype=maintype, subtype=subtype, filename=path.name)

    print(f"\nFrom:       {sender}\nTo:         {', '.join(to)}")
    if cc:
        print(f"Cc:         {', '.join(cc)}")
    if bcc:
        print(f"Bcc:        {len(bcc)} hidden recipient(s)")
    print(f"Subject:    {subject}\nAttachment: {path.name} ({size_text(path.stat().st_size)})")

    if mode == "preview":
        PREVIEW_FILE.write_text(
            "PREVIEW ONLY - nothing was sent.\n"
            f"Created: {datetime.now():%Y-%m-%d %H:%M:%S}\n\n"
            f"File '{path.name}' would be sent to {len(recipients)} recipient(s).\n\n"
            f"From:       {sender}\nTo:         {', '.join(to)}\n"
            f"Cc:         {', '.join(cc)}\nBcc:        {', '.join(bcc)}\n"
            f"Subject:    {subject}\nAttachment: {path.name} ({size_text(path.stat().st_size)})\n\n"
            f"---------- Message ----------\n{body}\n", encoding="utf-8")
        print(f"\nPreview saved: {PREVIEW_FILE}\nNothing was sent.")
        return

    if mode == "send" and CONFIRM_BEFORE_SEND:
        if input(f"\nSend '{path.name}' to {len(recipients)} recipient(s)? (y/n): ").strip().lower() != "y":
            raise SystemExit("Cancelled. Nothing was sent.")

    refused = send(msg, recipients, address, password, path)
    status = "SENT" if mode == "send" else "TEST"
    if refused:
        print("\nWARNING: the server refused these address(es) - they did NOT receive the email:")
        for addr, (code, reason) in refused.items():
            print(f"  {addr}: {code} {reason.decode(errors='ignore') if isinstance(reason, bytes) else reason}")
        log_row(status + " (PARTIAL)", recipients, path, "refused: " + ", ".join(refused))
    else:
        log_row(status, recipients, path)
    print(f"\nDone. Email accepted for {len(recipients) - len(refused)} of {len(recipients)} recipient(s). Logged in {LOG_FILE.name}")
    print("Note: a wrong address can still bounce later - check your inbox for a 'Delivery Status Notification'.")


if __name__ == "__main__":
    main()
