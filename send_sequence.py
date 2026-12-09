#!/usr/bin/env python3
"""
Outreach + 3 follow-ups, sent automatically.

You fill in recipients.csv. Run this script once a day (or leave it running
with --loop). It sends:
  stage 0 -> outreach email           (as soon as the row is added)
  stage 1 -> follow-up 1              (FOLLOWUP_GAPS_DAYS[0] days after outreach)
  stage 2 -> follow-up 2              (FOLLOWUP_GAPS_DAYS[1] days after follow-up 1)
  stage 3 -> follow-up 3              (FOLLOWUP_GAPS_DAYS[2] days after follow-up 2)

Any {placeholder} in templates.json is filled from the matching column in
recipients.csv. A missing value stops that row from sending (nothing goes
out with a blank bracket).

Setup (Gmail example):
  1. Turn on 2-step verification, then create an App Password.
  2. export SMTP_USER="you@gmail.com"
     export SMTP_PASS="your-app-password"
     (optional) export SMTP_HOST="smtp.gmail.com" SMTP_PORT=465
  3. python send_sequence.py --dry-run     # preview, sends nothing
  4. python send_sequence.py               # send what is due
  5. python send_sequence.py --loop        # keep running, check every hour

To stop a sequence for one person, put "replied" (or "stop") in their
`status` column.
"""
import argparse
import imaplib
import csv
import json
import os
import re
import smtplib
import ssl
import sys
import time
from datetime import datetime, timedelta
from email.message import EmailMessage
from pathlib import Path

HERE = Path(__file__).parent
CSV_PATH = HERE / "recipients.csv"
TEMPLATES_PATH = HERE / "templates.json"
LOG_PATH = HERE / "sent_log.csv"

FOLLOWUP_GAPS_DAYS = [3, 2, 1]       # days: outreach->FU1, FU1->FU2, FU2->FU3
SEND_HOUR_START, SEND_HOUR_END = 9, 17   # only send in this local-time window
MAX_PER_RUN = 30                      # safety cap per run
PAUSE_BETWEEN_EMAILS_SEC = 20         # avoid looking like a spam burst

STAGE_KEYS = ["outreach", "followup_1", "followup_2", "followup_3"]
SYSTEM_COLS = ["status", "stage", "last_sent"]


def load_templates():
    with open(TEMPLATES_PATH, encoding="utf-8") as f:
        return json.load(f)


def load_rows():
    with open(CSV_PATH, newline="", encoding="utf-8-sig") as f:  # utf-8-sig drops Excel's hidden BOM
        reader = csv.DictReader(f)
        fieldnames = reader.fieldnames or []
        rows = list(reader)
    for c in SYSTEM_COLS:
        if c not in fieldnames:
            fieldnames.append(c)
    return fieldnames, rows


def save_rows(fieldnames, rows):
    tmp = CSV_PATH.with_suffix(".tmp")
    with open(tmp, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        w.writerows(rows)
    tmp.replace(CSV_PATH)


def fill(text, row):
    """Fill {placeholders}; return (filled_text, missing_fields)."""
    missing = []

    def repl(m):
        key = m.group(1) or m.group(2)   # accepts {{name}} and {name}
        val = (row.get(key) or "").strip()
        if not val:
            missing.append(key)
            return m.group(0)
        return val

    return re.sub(r"\{\{(\w+)\}\}|\{(\w+)\}", repl, text), missing


def is_due(row):
    status = (row.get("status") or "").strip().lower()
    if status in ("replied", "stop", "done", "bounced"):
        return False
    stage = int(row.get("stage") or 0)
    if stage >= len(STAGE_KEYS):
        return False
    if stage == 0:
        return True
    last = row.get("last_sent")
    if not last:
        return True
    gap = FOLLOWUP_GAPS_DAYS[stage - 1]
    return datetime.now() >= datetime.fromisoformat(last) + timedelta(days=gap)


def build_message(sender, row, templates, stage):
    t = templates[STAGE_KEYS[stage]]
    subject, miss1 = fill(t["subject"], row)
    body, miss2 = fill(t["body"], row)
    missing = sorted(set(miss1 + miss2))
    msg = EmailMessage()
    msg["From"] = sender
    msg["To"] = row["email"].strip()
    msg["Subject"] = subject
    msg.set_content(body)
    # HTML copy so [text](url) links render as clickable links; plain text stays as-is
    import html as _html
    h = _html.escape(body)
    h = re.sub(r"\[([^\]]+)\]\((https?://[^)\s]+)\)", r'<a href="\2">\1</a>', h)
    h = h.replace("\n", "<br>\n")
    msg.add_alternative(f"<html><body style=\"font-family:Arial,sans-serif;font-size:14px\">{h}</body></html>",
                        subtype="html")
    return msg, missing


def log(row, stage, result):
    new = not LOG_PATH.exists()
    with open(LOG_PATH, "a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["time", "email", "stage", "result"])
        w.writerow([datetime.now().isoformat(timespec="seconds"),
                    row["email"], STAGE_KEYS[stage], result])


MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def has_replied(row, user, pw):
    """True if the vendor has written back since the first outreach.

    Looks in the Gmail inbox (over IMAP, same login) for
      (a) any mail FROM the vendor's address, or
      (b) any mail whose subject is our thread subject, not sent by us
          (catches a reply from a different address at the same company).
    """
    host = os.environ.get("IMAP_HOST", "imap.gmail.com")
    last = row.get("last_sent") or datetime.now().isoformat()
    d = datetime.fromisoformat(last) - timedelta(days=8)   # first outreach is at most 7 days before last_sent
    since = f"{d.day:02d}-{MONTHS[d.month - 1]}-{d.year}"
    vendor = row["email"].strip().replace('"', "")
    company = (row.get("company_name") or "").strip().replace('"', "")

    queries = [f'(SINCE {since} FROM "{vendor}")']
    if company:
        queries.append(f'(SINCE {since} SUBJECT "Your Company x {company}" NOT FROM "{user}")')

    M = imaplib.IMAP4_SSL(host, 993, timeout=30)
    try:
        M.login(user, pw)
        M.select("INBOX", readonly=True)
        for q in queries:
            typ, data = M.search(None, q)
            if typ == "OK" and data and data[0].split():
                return True
        return False
    finally:
        try:
            M.logout()
        except Exception:
            pass


def run_once(dry_run):
    now = datetime.now()
    if not dry_run and not (SEND_HOUR_START <= now.hour < SEND_HOUR_END):
        print(f"Outside send window ({SEND_HOUR_START}:00-{SEND_HOUR_END}:00); skipping.")
        return

    user = os.environ.get("SMTP_USER")
    pw = os.environ.get("SMTP_PASS")
    host = os.environ.get("SMTP_HOST", "smtp.gmail.com")
    port = int(os.environ.get("SMTP_PORT", "465"))
    if not dry_run and not (user and pw):
        sys.exit("Set SMTP_USER and SMTP_PASS first (see top of this file).")
    sender = os.environ.get("SENDER_NAME_EMAIL", user or "you@example.com")

    templates = load_templates()
    fieldnames, rows = load_rows()
    due = [r for r in rows if r.get("email") and is_due(r)][:MAX_PER_RUN]
    if not due:
        print("Nothing due.")
        return

    # If recipients.csv is open in Excel we could not record what was sent, and the
    # same email would go out again next run. So refuse to send until it is closed.
    if not dry_run:
        try:
            open(CSV_PATH, "a").close()
        except PermissionError:
            print("recipients.csv is open in another program (Excel?). Close it. "
                  "Nothing was sent; will try again next run.")
            return

    server = None
    if not dry_run:
        ctx = ssl.create_default_context()
        if port == 465:                      # SSL from the start (Gmail / Google Workspace)
            server = smtplib.SMTP_SSL(host, port, context=ctx, timeout=30)
        else:                                # 587: STARTTLS (Microsoft 365, Outlook, most others)
            server = smtplib.SMTP(host, port, timeout=30)
            server.ehlo()
            server.starttls(context=ctx)
            server.ehlo()
        server.login(user, pw)

    try:
        for row in due:
            stage = int(row.get("stage") or 0)
            msg, missing = build_message(sender, row, templates, stage)
            if missing:
                print(f"SKIP {row['email']} ({STAGE_KEYS[stage]}): fill in {', '.join(missing)}")
                log(row, stage, "skipped: missing " + ",".join(missing))
                continue
            if dry_run:
                print(f"\n--- DRY RUN: {STAGE_KEYS[stage]} to {row['email']} ---")
                print("Subject:", msg["Subject"])
                print(msg.get_body(preferencelist=("plain",)).get_content())
                continue
            if stage >= 1 and os.environ.get("CHECK_REPLIES", "on").lower() != "off":
                try:
                    replied = has_replied(row, user, pw)
                except Exception as e:
                    # can't verify -> do not risk emailing someone who already answered
                    print(f"HOLD {row['email']}: could not check replies ({type(e).__name__}: {e}). Not sending.")
                    log(row, stage, f"held: reply check failed: {e}")
                    continue
                if replied:
                    row["status"] = "replied"
                    save_rows(fieldnames, rows)
                    log(row, stage, "stopped: vendor replied")
                    print(f"STOP {row['email']}: vendor replied, no more follow-ups.")
                    continue
            try:
                server.send_message(msg)
            except Exception as e:  # keep going on one bad address
                print(f"FAIL {row['email']}: {e}")
                log(row, stage, f"failed: {e}")
                continue
            row["stage"] = str(stage + 1)
            row["last_sent"] = datetime.now().isoformat(timespec="seconds")
            if stage + 1 >= len(STAGE_KEYS):
                row["status"] = "done"
            save_rows(fieldnames, rows)   # save after every send
            log(row, stage, "sent")
            print(f"SENT {STAGE_KEYS[stage]} -> {row['email']}")
            time.sleep(PAUSE_BETWEEN_EMAILS_SEC)
    finally:
        if server:
            server.quit()


REPORT_PATH = HERE / "vendor_status.csv"
STAGE_TEXT = ["Not contacted yet", "Outreach sent", "Follow-up 1 sent", "Follow-up 2 sent",
              "All 3 follow-ups sent"]
NEXT_TEXT = ["Outreach", "Follow-up 1", "Follow-up 2", "Follow-up 3"]


def write_report():
    """Write a plain, readable status file (opens in Excel). Safe to call any time."""
    try:
        _, rows = load_rows()
    except Exception:
        return
    out = []
    for r in rows:
        if not r.get("email"):
            continue
        stage = max(0, min(int(r.get("stage") or 0), 4))
        status = (r.get("status") or "").strip().lower()
        last = r.get("last_sent") or ""
        if status in ("replied", "stop"):
            state, nxt, due = "Replied - sequence stopped", "-", "-"
        elif stage >= 4 or status == "done":
            state, nxt, due = "Finished - all emails sent", "-", "-"
        elif stage == 0:
            state, nxt, due = STAGE_TEXT[0], NEXT_TEXT[0], "Next run (9:00-17:00)"
        else:
            state, nxt = STAGE_TEXT[stage], NEXT_TEXT[stage]
            try:
                d = datetime.fromisoformat(last) + timedelta(days=FOLLOWUP_GAPS_DAYS[stage - 1])
                due = d.strftime("%a %d %b %Y, from %H:%M")
            except Exception:
                due = "-"
        try:
            last_txt = datetime.fromisoformat(last).strftime("%a %d %b %Y, %H:%M") if last else "-"
        except Exception:
            last_txt = last or "-"
        out.append({"Company": r.get("company_name", ""), "Email": r["email"],
                    "Where they are": state, "Last email sent": last_txt,
                    "Next email": nxt, "Next email due": due})
    try:
        with open(REPORT_PATH, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=["Company", "Email", "Where they are",
                                              "Last email sent", "Next email", "Next email due"])
            w.writeheader()
            w.writerows(out)
    except PermissionError:
        print("vendor_status.csv is open in another program; close it so it can refresh.")


def check_login():
    """Log in to the mail server and report; sends nothing."""
    user = os.environ.get("SMTP_USER")
    pw = os.environ.get("SMTP_PASS")
    host = os.environ.get("SMTP_HOST", "smtp.gmail.com")
    port = int(os.environ.get("SMTP_PORT", "465"))
    if not (user and pw):
        sys.exit("SMTP_USER / SMTP_PASS are not set in this window.")
    try:
        ctx = ssl.create_default_context()
        if port == 465:
            server = smtplib.SMTP_SSL(host, port, context=ctx, timeout=30)
        else:
            server = smtplib.SMTP(host, port, timeout=30)
            server.ehlo()
            server.starttls(context=ctx)
            server.ehlo()
        server.login(user, pw)
        server.quit()
        print(f"LOGIN OK as {user} via {host}:{port}. Nothing was sent.")
        try:
            M = imaplib.IMAP4_SSL(os.environ.get("IMAP_HOST", "imap.gmail.com"), 993, timeout=30)
            M.login(user, pw)
            M.logout()
            print("INBOX ACCESS OK: reply detection will work.")
        except Exception as e:
            print(f"INBOX ACCESS FAILED ({type(e).__name__}: {e}). Reply detection will not work; "
                  "turn on IMAP in Gmail settings -> Forwarding and POP/IMAP.")
    except smtplib.SMTPAuthenticationError:
        print("LOGIN FAILED: Gmail rejected the password. Use a fresh 16-letter App Password, no spaces.")
    except Exception as e:
        print(f"LOGIN FAILED: could not connect ({type(e).__name__}: {e}).")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry-run", action="store_true", help="preview only, send nothing")
    ap.add_argument("--loop", action="store_true", help="keep running, check hourly")
    ap.add_argument("--check-login", action="store_true", help="test the mail login, send nothing")
    args = ap.parse_args()
    if args.check_login:
        check_login()
        return
    if args.loop:
        while True:
            try:
                run_once(args.dry_run)
            except Exception as e:   # never let one failure stop the loop
                print(f"{datetime.now():%Y-%m-%d %H:%M} ERROR: {type(e).__name__}: {e} - will retry in 1 hour")
            if not args.dry_run:
                write_report()
            time.sleep(3600)
    else:
        run_once(args.dry_run)
        if not args.dry_run:
            write_report()


if __name__ == "__main__":
    main()