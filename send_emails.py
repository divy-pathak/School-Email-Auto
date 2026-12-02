#!/usr/bin/env python3
"""
Send the NLF Board Test Series email to every school in the Excel sheet.

Sheet columns used:  A "School Name" | C "Pri email" | E "Mail status" | F "sent date"
After each email the script writes "Sent" (or "Failed: <reason>") and the timestamp
back into the sheet, so re-running it skips schools already marked "Sent".

Usage:
  python3 send_emails.py --dry-run                 # build every email, send nothing
  python3 send_emails.py --test-to you@example.com # send ONE sample email to yourself
  python3 send_emails.py --limit 50                # send to the next 50 unsent schools
  python3 send_emails.py                           # send to all unsent schools
  python3 send_emails.py --retry-failed            # also retry rows marked "Failed"
"""

import argparse
import html
import imaplib
import mimetypes
import os
import smtplib
import ssl
import sys
import time
from datetime import datetime
from email.message import EmailMessage
from email.utils import formataddr, make_msgid
from pathlib import Path

import openpyxl

BASE = Path(__file__).resolve().parent
SUBJECT = "NLF All India CBSE Class 12 Board Test Series 2027 | {{School Name}}"
PLACEHOLDER = "{{School Name}}"

COL_NAME, COL_EMAIL, COL_STATUS, COL_DATE = 1, 3, 5, 6  # 1-based Excel columns


def load_env(path: Path) -> None:
    if not path.exists():
        return
    for line in path.read_text().splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, val = line.split("=", 1)
        os.environ.setdefault(key.strip(), val.strip().strip('"').strip("'"))


def cfg(key: str, default: str | None = None, required: bool = False) -> str:
    val = os.environ.get(key, default)
    if required and not val:
        sys.exit(f"Missing {key} in .env")
    return val or ""


def load_attachments() -> list[tuple[str, bytes, str, str]]:
    out = []
    for name in filter(None, (s.strip() for s in cfg("ATTACHMENTS", "Student_Report_Sample.pdf,School_Results_Report.pdf").split(","))):
        p = (BASE / name) if not Path(name).is_absolute() else Path(name)
        if not p.exists():
            sys.exit(f"Attachment not found: {p}")
        ctype = mimetypes.guess_type(p.name)[0] or "application/octet-stream"
        maintype, subtype = ctype.split("/", 1)
        out.append((p.name, p.read_bytes(), maintype, subtype))
    return out


def build_message(school: str, to_addr: str, text_tpl: str, html_tpl: str, attachments) -> EmailMessage:
    msg = EmailMessage()
    from_email = cfg("FROM_EMAIL", "partner@nextlifefoundation.org")
    msg["Subject"] = SUBJECT.replace(PLACEHOLDER, school)
    msg["From"] = formataddr((cfg("FROM_NAME", "Next Life Foundation"), from_email))
    msg["To"] = to_addr
    if cfg("REPLY_TO"):
        msg["Reply-To"] = cfg("REPLY_TO")
    msg["Message-ID"] = make_msgid(domain=from_email.split("@")[-1])
    msg.set_content(text_tpl.replace(PLACEHOLDER, school))
    msg.add_alternative(html_tpl.replace(PLACEHOLDER, html.escape(school)), subtype="html")
    for fname, data, maintype, subtype in attachments:
        msg.add_attachment(data, maintype=maintype, subtype=subtype, filename=fname)
    return msg


def connect() -> smtplib.SMTP:
    host = cfg("SMTP_HOST", required=True)
    port = int(cfg("SMTP_PORT", "587"))
    user, pwd = cfg("SMTP_USER", required=True), cfg("SMTP_PASSWORD", required=True)
    ctx = ssl.create_default_context()
    if port == 465:
        server = smtplib.SMTP_SSL(host, port, context=ctx, timeout=60)
    else:
        server = smtplib.SMTP(host, port, timeout=60)
        server.ehlo()
        server.starttls(context=ctx)
        server.ehlo()
    server.login(user, pwd)
    return server


class SentFolder:
    """Uploads a copy of each sent email to the mailbox's Sent folder over IMAP
    (SMTP only delivers mail; it never stores a copy in Sent)."""

    def __init__(self) -> None:
        self.enabled = cfg("SAVE_TO_SENT", "true").lower() in ("1", "true", "yes")
        self.imap = None
        self.folder = cfg("SENT_FOLDER")

    def _connect(self) -> None:
        self.imap = imaplib.IMAP4_SSL(cfg("IMAP_HOST", "imap.hostinger.com"), int(cfg("IMAP_PORT", "993")))
        self.imap.login(cfg("SMTP_USER", required=True), cfg("SMTP_PASSWORD", required=True))
        if not self.folder:  # auto-detect the folder flagged \Sent, else fall back to common names
            _, boxes = self.imap.list()
            names = []
            for b in boxes or []:
                line = b.decode(errors="ignore")
                name = line.rsplit(' "', 1)[-1].rstrip('"') if line.endswith('"') else line.split()[-1]
                if "\\Sent" in line:
                    self.folder = name
                    break
                names.append(name)
            else:
                self.folder = next((n for n in ("Sent", "INBOX.Sent", "Sent Items", "Sent Messages") if n in names), "Sent")

    def save(self, msg: EmailMessage) -> None:
        if not self.enabled:
            return
        for attempt in (1, 2):
            try:
                if self.imap is None:
                    self._connect()
                folder = f'"{self.folder}"' if " " in self.folder else self.folder
                typ, data = self.imap.append(folder, "\\Seen", imaplib.Time2Internaldate(time.time()), msg.as_bytes())
                if typ != "OK":
                    raise imaplib.IMAP4.error(str(data))
                return
            except (imaplib.IMAP4.error, OSError) as e:
                self.imap = None
                if attempt == 2:
                    log(f"  (warning: email was sent, but saving a copy to Sent failed: {e})")

    def close(self) -> None:
        try:
            if self.imap:
                self.imap.logout()
        except Exception:
            pass


def log(line: str) -> None:
    print(line, flush=True)
    (BASE / "logs").mkdir(exist_ok=True)
    with open(BASE / "logs" / f"send_{datetime.now():%Y%m%d}.log", "a") as f:
        f.write(f"{datetime.now():%Y-%m-%d %H:%M:%S} {line}\n")


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--dry-run", action="store_true", help="build emails but do not send or modify the sheet")
    ap.add_argument("--test-to", metavar="EMAIL", help="send a single sample email (first school) to this address")
    ap.add_argument("--limit", type=int, default=0, help="max emails to send this run (0 = no limit)")
    ap.add_argument("--retry-failed", action="store_true", help="also resend rows marked Failed")
    ap.add_argument("--delay", type=float, help="seconds between emails (overrides DELAY_SECONDS)")
    args = ap.parse_args()

    load_env(BASE / ".env")
    excel = BASE / cfg("EXCEL_FILE", "1 DEC mail sent.xlsx")
    delay = args.delay if args.delay is not None else float(cfg("DELAY_SECONDS", "15"))
    text_tpl = (BASE / "templates" / "email.txt").read_text()
    html_tpl = (BASE / "templates" / "email.html").read_text()
    attachments = load_attachments()

    wb = openpyxl.load_workbook(excel)
    ws = wb.active

    # Collect pending rows
    pending = []
    for r in range(2, ws.max_row + 1):
        school = str(ws.cell(r, COL_NAME).value or "").strip()
        email = str(ws.cell(r, COL_EMAIL).value or "").strip()
        status = str(ws.cell(r, COL_STATUS).value or "").strip()
        if not school or not email:
            continue
        if status.lower() == "sent":
            continue
        if status.lower().startswith("failed") and not args.retry_failed:
            continue
        pending.append((r, school, email))

    if args.test_to:
        if not pending:
            sys.exit("No rows available to build a sample from.")
        r, school, _ = pending[0]
        msg = build_message(school, args.test_to, text_tpl, html_tpl, attachments)
        with connect() as server:
            server.send_message(msg)
        log(f"TEST sent sample for '{school}' to {args.test_to}")
        sent_folder = SentFolder()
        sent_folder.save(msg)
        sent_folder.close()
        return

    if args.limit:
        pending = pending[: args.limit]

    print(f"{len(pending)} emails to send | attachments: {[a[0] for a in attachments]} | delay {delay}s")
    if args.dry_run:
        for r, school, email in pending[:5]:
            m = build_message(school, email, text_tpl, html_tpl, attachments)
            print(f"  row {r}: {email:40} | {m['Subject']}")
        if len(pending) > 5:
            print(f"  ... and {len(pending) - 5} more")
        print("Dry run: nothing sent.")
        return

    if not pending:
        print("Nothing to send.")
        return

    sent = failed = 0
    server = connect()
    sent_folder = SentFolder()
    try:
        for i, (r, school, email) in enumerate(pending, 1):
            msg = build_message(school, email, text_tpl, html_tpl, attachments)
            for attempt in (1, 2):
                try:
                    server.send_message(msg)
                    ws.cell(r, COL_STATUS).value = "Sent"
                    sent += 1
                    log(f"[{i}/{len(pending)}] SENT   row {r} {email} ({school})")
                    sent_folder.save(msg)
                    break
                except smtplib.SMTPException as e:
                    # SMTP-level rejection (bad address, refused recipient, ...) - unless the
                    # connection itself dropped, in which case reconnect and retry once.
                    if isinstance(e, smtplib.SMTPServerDisconnected) and attempt == 1:
                        log(f"  connection lost ({e}); reconnecting...")
                        time.sleep(5)
                        server = connect()
                        continue
                    ws.cell(r, COL_STATUS).value = f"Failed: {e}"[:250]
                    failed += 1
                    log(f"[{i}/{len(pending)}] FAILED row {r} {email}: {e}")
                    break
                except OSError as e:  # network / socket errors
                    if attempt == 1:
                        log(f"  network error ({e}); reconnecting...")
                        time.sleep(5)
                        server = connect()
                        continue
                    ws.cell(r, COL_STATUS).value = f"Failed: {e}"[:250]
                    failed += 1
                    log(f"[{i}/{len(pending)}] FAILED row {r} {email}: {e}")
            ws.cell(r, COL_DATE).value = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            wb.save(excel)  # save after every email so progress survives a crash / Ctrl+C
            if i < len(pending):
                time.sleep(delay)
    except KeyboardInterrupt:
        log("Interrupted by user; progress saved.")
    finally:
        wb.save(excel)
        sent_folder.close()
        try:
            server.quit()
        except Exception:
            pass
    log(f"Done. Sent: {sent}, Failed: {failed}")


if __name__ == "__main__":
    main()
