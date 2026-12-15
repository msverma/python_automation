import csv
import html
import os
import re
import smtplib
import ssl
import time
import warnings
from datetime import date, datetime
from email.message import EmailMessage
from email.utils import formataddr
from pathlib import Path

# =====================  SETTINGS: change these  =====================
MODE = "test"       # "preview" = send nothing, just show/save the email
                       # "test"    = send ONLY to yourself, subject starts with [TEST]
                       # "send"    = send to everyone below

REPORT_FOLDER  = Path(r"D:\JN\Monthly_Report\Reports") #put the path of the folder where the report is generated
REPORT_PATTERN = "Sales_Report_*.xlsx"      # the newest matching file is attached
MAX_AGE_DAYS   = 7                          # refuse to send a report older than this
MAX_SIZE_MB    = 18                         # Gmail's limit is 25 MB (email adds ~33% overhead)

TO  = ["madhusudanverma27@gmail.com"]               # replace with real addresses
CC  = ["madhusudanvermavns123@gmail.com","madhusudanverma27@gmail.com"]
BCC = []

SENDER_NAME = "Sales Reporting"             # name people see in "From"
SUBJECT     = "Sales Report - {date}"       # {date} becomes e.g. 15 Dec 2026
GREETING    = "Hi team,"
INTRO       = "Please find the latest sales report attached. Key figures are below."

LOG_FILE = REPORT_FOLDER / "sent_log.csv"
RETRIES  = 3
SMTP_HOST = "smtp.gmail.com"
SMTP_PORT = 465        # 465 = SSL.  If you get "Connection unexpectedly closed", change this to 587 (STARTTLS)
# Your Gmail address and app password go in a file named .env next to this script (see .env.example)
# ====================================================================

ENV_FILE = Path(__file__).with_name(".env")
EXCEL_TYPE = "vnd.openxmlformats-officedocument.spreadsheetml.sheet"
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def fail(msg):
    raise SystemExit(f"\nERROR: {msg}")


def load_env():
    """Reads KEY=VALUE lines from .env (no extra library needed)."""
    if ENV_FILE.exists():
        for line in ENV_FILE.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                key, value = line.split("=", 1)
                os.environ.setdefault(key.strip(), value.strip().strip('"').strip("'"))


def find_report():
    if not REPORT_FOLDER.exists():
        fail(f"Report folder not found: {REPORT_FOLDER}")
    files = [f for f in REPORT_FOLDER.glob(REPORT_PATTERN) if not f.name.startswith("~$")]
    if not files:
        fail(f"No file matching {REPORT_PATTERN} in {REPORT_FOLDER}. Run make_sales_report.py first.")
    latest = max(files, key=lambda f: f.stat().st_mtime)
    age = (time.time() - latest.stat().st_mtime) / 86400
    size = latest.stat().st_size / 1024 / 1024
    if age > MAX_AGE_DAYS:
        fail(f"{latest.name} is {age:.0f} days old (limit {MAX_AGE_DAYS}). "
             f"Run make_sales_report.py again, or raise MAX_AGE_DAYS.")
    if size > MAX_SIZE_MB:
        fail(f"{latest.name} is {size:.1f} MB (limit {MAX_SIZE_MB} MB). Share it through a link instead.")
    print(f"Report: {latest.name} ({size:.1f} MB, {age:.0f} day(s) old)")
    return latest


def read_summary(path):
    """Pulls the headline figures and highlights from the report's Summary sheet."""
    from openpyxl import load_workbook
    warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")   # harmless notes about chart/format extensions
    ws = load_workbook(path, data_only=True)["Summary"]
    cards, bullets = [], []
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if not isinstance(v, str):
                continue
            if v.startswith("•"):
                bullets.append(v.lstrip("•").strip())
            elif v.isupper() and len(v) < 30:
                below = ws.cell(row=c.row + 1, column=c.column)
                if below.value is None:
                    continue
                val, fmt = below.value, below.number_format
                if isinstance(val, str):
                    text = val
                elif "%" in fmt:
                    text = f"{val:.1%}"
                elif '"' in fmt:
                    symbol = re.search(r'"([^"]*)"', fmt).group(1)
                    text = f"-{symbol}{abs(val):,.0f}" if val < 0 else f"{symbol}{val:,.0f}"
                else:
                    text = f"{val:,.0f}"
                cards.append((v.title(), text))
    subtitle = ws["B3"].value or ""
    return cards, bullets, subtitle


def build_bodies(cards, bullets, subtitle, filename):
    e = html.escape
    plain = [GREETING, "", INTRO, ""]
    plain += [f"{label}: {value}" for label, value in cards]
    if bullets:
        plain += ["", "Highlights:"] + [f"- {b}" for b in bullets]
    plain += ["", f"Attachment: {filename}", "", "Regards,", SENDER_NAME]

    td = "width='150' style='background:#EEF3FA;padding:8px;vertical-align:top;border:3px solid #ffffff'"
    rows = ""
    for i in range(0, len(cards), 4):
        rows += "<tr>" + "".join(
            f"<td {td}><div style='font-size:11px;color:#595959'>{e(l.upper())}</div>"
            f"<div style='font-size:16px;font-weight:bold;color:#2E75B6;{'white-space:nowrap' if any(ch.isdigit() for ch in v) else ''}'>{e(v)}</div></td>"
            for l, v in cards[i:i + 4]) + "</tr>"
    bullet_html = "".join(f"<li style='margin-bottom:6px'>{e(b)}</li>" for b in bullets)
    page = f"""<html><body style="font-family:Calibri,Arial,sans-serif;font-size:14px;color:#222;">
<div style="max-width:640px">
<p>{e(GREETING)}</p><p>{e(INTRO)}</p>
{f'<p style="color:#595959;font-size:12px">{e(subtitle)}</p>' if subtitle else ''}
<table width="600" cellspacing="0" cellpadding="0" style="width:600px;max-width:100%;border-collapse:collapse;table-layout:fixed">{rows}</table>
{f'<h3 style="color:#2E75B6;margin-bottom:6px">Highlights</h3><ul style="padding-left:18px">{bullet_html}</ul>' if bullets else ''}
<p>The full report is attached: <b>{e(filename)}</b></p>
<p>Regards,<br>{e(SENDER_NAME)}</p>
</div></body></html>"""
    return "\n".join(plain), page


def check_addresses(label, addresses):
    bad = [a for a in addresses if not EMAIL_RE.match(a)]
    if bad:
        fail(f"{label} has invalid address(es): {bad}")


def log_row(status, recipients, report, note=""):
    new = not LOG_FILE.exists()
    LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
    with open(LOG_FILE, "a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["time", "status", "recipients", "file", "size_mb", "note"])
        w.writerow([datetime.now().strftime("%Y-%m-%d %H:%M:%S"), status, "; ".join(recipients),
                    report.name, f"{report.stat().st_size / 1024 / 1024:.2f}", note])


def send(msg, recipients, address, password, report):
    context = ssl.create_default_context()
    last = None
    for attempt in range(1, RETRIES + 1):
        try:
            print(f"Sending (attempt {attempt}/{RETRIES}) ...")
            if SMTP_PORT == 465:
                server = smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT, context=context, timeout=60)
            else:                                            # 587: connect plainly, then upgrade to TLS
                server = smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=60)
                server.ehlo()
                server.starttls(context=context)
                server.ehlo()
            with server:
                server.login(address, password)
                server.send_message(msg, to_addrs=recipients)   # BCC people get it but are not in the headers
            return
        except smtplib.SMTPAuthenticationError:
            log_row("FAILED", recipients, report, "login rejected")
            fail("Gmail rejected the login. Use a 16-character APP PASSWORD (not your normal password) "
                 "and make sure 2-Step Verification is on. Google account > Security > App passwords.")
        except smtplib.SMTPRecipientsRefused as exc:
            log_row("FAILED", recipients, report, "recipient refused")
            fail(f"Gmail refused these recipients: {list(exc.recipients)}")
        except (smtplib.SMTPException, OSError) as exc:
            last = exc
            print(f"  Failed: {exc}")
            if attempt < RETRIES:
                time.sleep(5 * attempt)
    log_row("FAILED", recipients, report, str(last))
    other = 587 if SMTP_PORT == 465 else 465
    fail(f"Could not send after {RETRIES} attempts: {last}\n"
         f"Port {SMTP_PORT} may be blocked by your network, firewall or antivirus. "
         f"Try SMTP_PORT = {other}, a phone hotspot, or switching off your antivirus's email scanning.")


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
        fail("Missing GMAIL_ADDRESS or GMAIL_APP_PASSWORD. Create a .env file next to this script (see .env.example).")

    report = find_report()
    try:
        cards, bullets, subtitle = read_summary(report)
        print(f"Read Summary sheet: {len(cards)} figures, {len(bullets)} highlights")
    except Exception as exc:
        cards, bullets, subtitle = [], [], ""
        print(f"  WARNING: could not read the Summary sheet ({exc}) - email will have no figures")

    check_addresses("TO", TO); check_addresses("CC", CC); check_addresses("BCC", BCC)
    to, cc, bcc = list(TO), list(CC), list(BCC)
    subject = SUBJECT.format(date=date.today().strftime("%d %b %Y"))
    if mode == "test":
        to, cc, bcc, subject = [address], [], [], "[TEST] " + subject
    if mode == "send":
        if not to:
            fail("TO is empty.")
        if any(a.lower().endswith("@example.com") for a in to + cc + bcc):
            fail("Replace the placeholder @example.com address(es) in TO/CC/BCC first.")

    plain, page = build_bodies(cards, bullets, subtitle, report.name)
    msg = EmailMessage()
    msg["From"] = formataddr((SENDER_NAME, address or "your.name@gmail.com"))
    msg["To"] = ", ".join(to)
    if cc:
        msg["Cc"] = ", ".join(cc)
    msg["Subject"] = subject
    msg.set_content(plain)
    msg.add_alternative(page, subtype="html")
    msg.add_attachment(report.read_bytes(), maintype="application", subtype=EXCEL_TYPE, filename=report.name)

    recipients = to + cc + bcc
    print(f"\nFrom:    {msg['From']}\nTo:      {msg['To']}")
    if cc:
        print(f"Cc:      {msg['Cc']}")
    if bcc:
        print(f"Bcc:     {len(bcc)} hidden recipient(s)")
    print(f"Subject: {subject}\nAttach:  {report.name}")

    if mode == "preview":
        preview = REPORT_FOLDER / "email_preview.html"
        preview.write_text(page, encoding="utf-8")
        print(f"\nPreview saved: {preview}\nOpen it in your browser to see the email body. Nothing was sent.")
        return

    send(msg, recipients, address, password, report)
    log_row("SENT" if mode == "send" else "TEST", recipients, report)
    print(f"\nDone. Email sent to {len(recipients)} recipient(s). Logged in {LOG_FILE.name}")


if __name__ == "__main__":
    main()
