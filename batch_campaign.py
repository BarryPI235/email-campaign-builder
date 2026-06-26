#!/usr/bin/env python3
"""
Batch Email Campaign Sender — Standalone CLI Script
Reads contacts from Excel, personalizes with HTML template, sends via SMTP.

Usage:
    python batch_campaign.py --excel contacts.xlsx --template email.html --subjects subjects.json [options]

Features:
  - Resume from any contact index with --start-from
  - WeCom webhook progress push with --wecom-webhook
  - DNS retry + IP fallback for SMTP connectivity
  - Shared progress file (batch_progress.json) for /progress monitor page
  - IMAP sent-folder sync
  - Daily send limit, batch pause, deduplication by company/email
"""

import json
import os
import re
import smtplib
import socket
import imaplib
import time
import uuid
import random
import openpyxl
from datetime import datetime, timezone, timedelta
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.utils import formatdate
from pathlib import Path
import requests  # for WeCom webhook push

# ─── Paths ─────────────────────────────────────────────
BASE_DIR = Path(__file__).parent

# ─── WeCom Webhook (set via --wecom-webhook) ─────────
WECOM_WEBHOOK_URL = ""

# ─── Progress File ──────────────────────────────────────
PROGRESS_FILE = BASE_DIR / "batch_progress.json"


# ─── Load Config ──────────────────────────────────────────
def load_config(config_path=None):
    path = Path(config_path) if config_path else BASE_DIR / "config.json"
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


# ─── WeCom Push Helpers ───────────────────────────────
def push_wecom(text):
    """Push text message to WeCom webhook, silently fail."""
    if not WECOM_WEBHOOK_URL:
        return
    try:
        resp = requests.post(
            WECOM_WEBHOOK_URL,
            json={"msgtype": "text", "text": {"content": text}},
            timeout=10,
        )
        if resp.status_code == 200:
            print(f"  [WeCom] Push OK")
        else:
            print(f"  [WeCom] Push failed: {resp.status_code}")
    except Exception as e:
        print(f"  [WeCom] Push error: {e}")


def push_wecom_progress(sent, failed, total, current_email="", delay_sec=30):
    """Push progress summary to WeCom every N emails."""
    pct = round(sent / total * 100) if total > 0 else 0
    eta_min = round((total - sent) * delay_sec / 60) if total > sent else 0
    text = f"""📧 Email Campaign Progress
✅ Sent: {sent}/{total} ({pct}%)
❌ Failed: {failed}
⏳ Remaining: {total - sent}, ~{eta_min} min
📨 Current: {current_email}
"""
    push_wecom(text)


def write_progress(sent, failed, total, current, running, log_line="", batch_name="Batch Campaign"):
    """Write shared progress file for server.py /progress page."""
    try:
        data = {
            "running": running,
            "name": batch_name,
            "total": total,
            "sent": sent,
            "failed": failed,
            "current": current,
            "pct": round(sent / total * 100, 1) if total > 0 else 0,
            "updated_at": datetime.now().isoformat(),
            "log": [],
        }
        if log_line:
            old = []
            if PROGRESS_FILE.exists():
                try:
                    with open(PROGRESS_FILE, "r", encoding="utf-8") as f:
                        old = json.load(f).get("log", [])
                except:
                    pass
            old.append(f"[{datetime.now().strftime('%H:%M:%S')}] {log_line}")
            data["log"] = old[-50:]
        else:
            if PROGRESS_FILE.exists():
                try:
                    with open(PROGRESS_FILE, "r", encoding="utf-8") as f:
                        data["log"] = json.load(f).get("log", [])[-50:]
                except:
                    pass

        with open(PROGRESS_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"  [Progress] Write failed: {e}")


# ─── Helpers ──────────────────────────────────────────────
def clean_email(raw):
    if not raw:
        return ""
    s = str(raw)
    for ch in ["\u200b", "\u200c", "\u200d", "\u200e", "\u200f", "\ufeff",
               "\u00ad", "\u2000", "\u2001", "\u2002", "\u2003",
               "\u2004", "\u2005", "\u2006", "\u2007", "\u2008",
               "\u2009", "\u200a"]:
        s = s.replace(ch, "")
    s = s.replace("\u00a0", " ")
    s = s.strip()
    m = re.search(r"<\s*([^>]+)\s*>", s)
    if m:
        s = m.group(1).strip()
    s = re.sub(r"\s+", "", s)
    return s


def validate_email(email_str):
    if not email_str:
        return False
    return re.match(
        r"^[a-zA-Z0-9][a-zA-Z0-9._%+\-]*@[a-zA-Z0-9][a-zA-Z0-9.\-]*\.[a-zA-Z]{2,}$",
        email_str
    ) is not None


def strip_html_for_plain(html):
    text = html
    for tag in ["</div>", "</p>", "</h1>", "</h2>", "</h3>", "</h4>", "</h5>", "</h6>",
                "</li>", "</tr>", "</table>", "</blockquote>", "<br>", "<br/>", "<br />"]:
        text = re.sub(tag, "\n", text, flags=re.IGNORECASE)
    text = re.sub(r'<a[^>]*href=["\']([^"\']+)["\'][^>]*>([^<]*)</a>', r'\2 (\1)', text, flags=re.IGNORECASE)
    text = re.sub(r"<[^>]+>", "", text)
    text = text.replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">")
    text = text.replace("&quot;", '"').replace("&#39;", "'").replace("&nbsp;", " ")
    text = text.replace("&mdash;", "\u2014").replace("&rarr;", "\u2192").replace("&ndash;", "\u2013")
    text = re.sub(r"\n\s*\n\s*\n+", "\n\n", text)
    text = re.sub(r" +", " ", text)
    return text.strip()


def sanitize_html(html):
    html = re.sub(r'<link\b[^>]*stylesheet[^>]*>', '', html, flags=re.IGNORECASE)
    html = re.sub(r'@import\s+url\([^)]+\)\s*;?', '', html, flags=re.IGNORECASE)
    html = re.sub(r'@import\s+["\'][^"\']+["\']\s*;?', '', html, flags=re.IGNORECASE)
    return html


def _save_to_sent_folder(msg_bytes, smtp_cfg):
    try:
        tz_cn = timezone(timedelta(hours=8))
        now_aware = datetime.now(tz_cn)
        imap_host = smtp_cfg.get("imap_host", "imap.exmail.qq.com")
        imap_port = smtp_cfg.get("imap_port", 993)
        imap_folder = '"Sent Messages"'
        imap = imaplib.IMAP4_SSL(imap_host, imap_port, timeout=15)
        imap.login(smtp_cfg["username"], smtp_cfg["password"])
        imap.append(imap_folder, "\\Seen", imaplib.Time2Internaldate(now_aware), msg_bytes)
        imap.logout()
        return True
    except Exception as e:
        print(f"  [IMAP] Sync failed: {e}")
        return False


def personalize_email(html, greet_name):
    """Replace [Client Name] and Dear placeholders with actual name."""
    html = html.replace("[Client Name]", greet_name)
    html = html.replace("[ClientName]", greet_name)
    return html


# ─── Parse Excel ──────────────────────────────────────────
def parse_excel(filepath, start_row=1, email_col=None, exclude_self=None):
    """Parse Excel contacts. Returns list of dicts with company, contact, email, etc.

    Auto-detects email column. Deduplicates by email and company.
    start_row: 1-indexed row to start reading from.
    """
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))

    if not rows:
        return []

    # Header row
    header = [str(c).strip() if c else "" for c in rows[0]]

    # Find email column index
    email_idx = None
    if email_col:
        for i, h in enumerate(header):
            if email_col.lower() in h.lower():
                email_idx = i
                break
    if email_idx is None:
        for i, h in enumerate(header):
            if "邮箱" in h or "email" in h.lower():
                email_idx = i
                break
    if email_idx is None:
        print("ERROR: No email column found. Please ensure column header contains 'email' or '邮箱'.")
        return []

    contacts = []
    seen_emails = set()
    seen_companies = set()

    for i in range(max(start_row - 1, 1), len(rows)):
        r = rows[i]
        row_vals = [str(c).strip() if c else "" for c in r]

        email_raw = row_vals[email_idx] if email_idx < len(row_vals) else ""
        email_candidates = re.split(r'[;\n]', email_raw) if email_raw else []

        for e_raw in email_candidates:
            cleaned = clean_email(e_raw)
            if not cleaned or not validate_email(cleaned):
                continue
            if cleaned in seen_emails:
                continue
            if exclude_self and cleaned.lower().rstrip(".") == exclude_self.lower():
                continue

            # Build contact dict
            contact = {header[j]: row_vals[j] for j in range(min(len(header), len(row_vals)))}
            contact["_email"] = cleaned
            contact["_row"] = i + 1

            # Deduplicate by company (use first column as company name if available)
            company_key = row_vals[0].lower() if row_vals[0] and row_vals[0].lower() != "none" else ""
            if company_key and company_key in seen_companies:
                continue

            seen_emails.add(cleaned)
            if company_key:
                seen_companies.add(company_key)

            contacts.append(contact)
            break  # one email per company

    return contacts


# ─── Main Send Logic ─────────────────────────────────────
def main():
    import argparse

    parser = argparse.ArgumentParser(description="Batch Email Campaign Sender")
    parser.add_argument("--excel", required=True, help="Path to Excel file with contacts")
    parser.add_argument("--template", required=True, help="Path to HTML email template")
    parser.add_argument("--subjects", required=True, help="Path to JSON file with subject lines array")
    parser.add_argument("--start-from", type=int, default=1, help="Resume from contact N (1-indexed)")
    parser.add_argument("--batch-name", default="Batch Campaign", help="Name for this batch (shown in progress monitor)")
    parser.add_argument("--email-col", default="email", help="Keyword to find email column (default: email)")
    parser.add_argument("--start-row", type=int, default=2, help="Excel row to start reading from (1-indexed)")
    parser.add_argument("--wecom-webhook", default="", help="WeCom bot webhook URL")
    parser.add_argument("--config", default=None, help="Path to config.json (default: ./config.json)")
    parser.add_argument("--delay", type=int, default=None, help="Override delay between emails (seconds)")
    parser.add_argument("--batch-size", type=int, default=None, help="Override batch size before pause")
    parser.add_argument("--batch-pause", type=int, default=None, help="Override batch pause (minutes)")
    parser.add_argument("--smtp-ips", default="", help="Comma-separated SMTP IP fallbacks (e.g. 1.2.3.4,5.6.7.8)")
    parser.add_argument("--seed", type=int, default=42, help="Random seed for subject assignment (default: 42)")
    args = parser.parse_args()

    # Load config
    cfg = load_config(args.config)
    smtp_cfg = cfg["smtp"]
    send_cfg = cfg.get("send_settings", {})

    SMTP_HOST = smtp_cfg["host"]
    SMTP_PORT = smtp_cfg["port"]
    SMTP_USER = smtp_cfg["username"]
    SMTP_PASS = smtp_cfg["password"]
    SENDER_NAME = smtp_cfg.get("sender_name", smtp_cfg["username"])
    SENDER_EMAIL = smtp_cfg["sender_email"]
    USE_SSL = smtp_cfg.get("use_ssl", True)
    DELAY_SECONDS = args.delay if args.delay is not None else send_cfg.get("delay_seconds", 30)
    BATCH_SIZE = args.batch_size if args.batch_size is not None else send_cfg.get("batch_size", 30)
    BATCH_PAUSE_MINUTES = args.batch_pause if args.batch_pause is not None else send_cfg.get("batch_pause_minutes", 10)
    SENDER_DOMAIN = SENDER_EMAIL.split("@")[1]
    SMTP_IPS = [ip.strip() for ip in args.smtp_ips.split(",") if ip.strip()] if args.smtp_ips else []

    # WeCom webhook
    global WECOM_WEBHOOK_URL
    WECOM_WEBHOOK_URL = args.wecom_webhook

    print("\n" + "=" * 65)
    print(f"  Batch Campaign Sender — {args.batch_name}")
    print(f"  Sender: {SENDER_EMAIL}")
    print(f"  Delay: {DELAY_SECONDS}s | Batch: {BATCH_SIZE}/pause")
    if args.start_from > 1:
        print(f"  Resuming from contact #{args.start_from}")
    print("=" * 65 + "\n")

    # 1. Load subjects
    try:
        with open(args.subjects, "r", encoding="utf-8") as f:
            subjects_data = json.load(f)
        if isinstance(subjects_data, list):
            SUBJECTS = subjects_data
        elif isinstance(subjects_data, dict):
            SUBJECTS = subjects_data.get("subjects", subjects_data.get("items", []))
        else:
            SUBJECTS = [str(subjects_data)]
        if not SUBJECTS:
            print("ERROR: No subject lines found in subjects file.")
            return
    except Exception as e:
        print(f"ERROR: Failed to load subjects: {e}")
        return

    # 2. Parse Excel
    contacts = parse_excel(args.excel, start_row=args.start_row,
                           email_col=args.email_col, exclude_self=SENDER_EMAIL)
    print(f"Parsed {len(contacts)} deduplicated contacts\n")

    if not contacts:
        print("No valid contacts found. Aborting.")
        return

    # 3. Read HTML template
    try:
        with open(args.template, "r", encoding="utf-8") as f:
            html_template = f.read()
        print(f"Loaded template: {os.path.basename(args.template)}")
    except Exception as e:
        print(f"ERROR: Failed to load template: {e}")
        return

    # 4. Assign random subjects
    random.seed(args.seed)
    for c in contacts:
        c["_subject"] = random.choice(SUBJECTS)

    # 5. Slice from start_from
    if args.start_from > 1:
        print(f"  Skipping first {args.start_from - 1} contacts (already sent)\n")
        contacts = contacts[args.start_from - 1:]

    # 6. Preview table
    print(f"\n{'#':<4} {'Email':<40} {'Subject'}")
    print("-" * 100)
    for i, c in enumerate(contacts):
        subj_short = c["_subject"][:50] + "..." if len(c["_subject"]) > 50 else c["_subject"]
        print(f"{args.start_from + i:<4} {c['_email'][:38]:<40} {subj_short}")

    print(f"\nTotal: {len(contacts)} emails to send")
    print(f"Estimated time: ~{len(contacts) * DELAY_SECONDS // 60} minutes\n")

    # 7. SMTP Connect
    server = _connect_smtp(SMTP_HOST, SMTP_PORT, SMTP_USER, SMTP_PASS, USE_SSL, SMTP_IPS)
    if not server:
        return

    # 8. Send loop
    sent = 0
    failed = 0
    log_records = []

    try:
        for idx, contact in enumerate(contacts):
            to_email = contact["_email"]
            subject = contact["_subject"]
            greet_name = contact.get("联系人") or contact.get("contact", "").split(",")[-1].strip() if "," in contact.get("contact", "") else contact.get("contact", "")

            # Personalize HTML
            html = personalize_email(html_template, greet_name if greet_name else "Team")
            html = sanitize_html(html)

            # Generate plain text fallback
            plain = strip_html_for_plain(html)

            # Build message
            msg = MIMEMultipart("mixed")
            msg["From"] = f"{SENDER_NAME} <{SENDER_EMAIL}>"
            msg["To"] = to_email
            msg["Subject"] = subject
            msg["Date"] = formatdate(localtime=True)
            msg["Message-ID"] = f"<{uuid.uuid4()}@{SENDER_DOMAIN}>"
            msg["Reply-To"] = SENDER_EMAIL

            # HTML + plain multipart/alternative
            body_part = MIMEMultipart("alternative")
            body_part.attach(MIMEText(plain, "plain", "utf-8"))
            body_part.attach(MIMEText(html, "html", "utf-8"))
            msg.attach(body_part)

            # Send
            try:
                server.send_message(msg)
                sent += 1

                # IMAP sync
                msg_bytes = msg.as_bytes()
                imap_ok = _save_to_sent_folder(msg_bytes, smtp_cfg)
                imap_tag = "IMAP OK" if imap_ok else "IMAP FAIL"

                log_line = f"OK [{args.start_from + idx}/{args.start_from - 1 + len(contacts)}] {to_email} — {subject[:40]}... ({imap_tag})"
                print(log_line)

                write_progress(sent, failed, len(contacts), True, log_line, args.batch_name)

                if sent % 5 == 0:
                    push_wecom_progress(sent, failed, len(contacts), to_email, DELAY_SECONDS)

                log_records.append({
                    "time": datetime.now().isoformat(),
                    "to": to_email,
                    "subject": subject,
                    "status": "sent",
                    "imap_sync": imap_ok,
                })
            except Exception as e:
                failed += 1
                log_line = f"FAIL [{args.start_from + idx}] {to_email} — {e}"
                print(log_line)
                write_progress(sent, failed, len(contacts), True, log_line, args.batch_name)

                log_records.append({
                    "time": datetime.now().isoformat(),
                    "to": to_email,
                    "subject": subject,
                    "status": "failed",
                    "error": str(e),
                })

            # Delay
            if idx < len(contacts) - 1:
                remaining = len(contacts) - idx - 1
                eta_min = (remaining * DELAY_SECONDS) // 60
                print(f"  ... {DELAY_SECONDS}s pause ({remaining} remaining, ~{eta_min}min ETA)")
                time.sleep(DELAY_SECONDS)

            # Batch pause
            if (idx + 1) % BATCH_SIZE == 0 and (idx + 1) < len(contacts):
                print(f"\n  Batch pause: {BATCH_PAUSE_MINUTES}min after {idx+1} emails...\n")
                time.sleep(BATCH_PAUSE_MINUTES * 60)

    except KeyboardInterrupt:
        print("\n\nInterrupted by user!")
    except Exception as e:
        print(f"\nUnexpected error: {e}")
    finally:
        try:
            server.quit()
        except:
            pass
        write_progress(sent, failed, len(contacts), False,
                       f"DONE: sent={sent}, failed={failed}", args.batch_name)
        push_wecom(
            f"✅ Email campaign complete!\n"
            f"Sent: {sent}/{len(contacts)}\n"
            f"Failed: {failed}\n"
            f"Log: {batch_log_path}"
        )

    # 9. Save log
    log_dir = BASE_DIR / "logs"
    log_dir.mkdir(exist_ok=True)
    today = datetime.now().strftime("%Y-%m-%d")
    batch_log_path = log_dir / f"batch_{today}_{uuid.uuid4().hex[:8]}.json"

    with open(batch_log_path, "w", encoding="utf-8") as f:
        json.dump({
            "batch": args.batch_name,
            "timestamp": datetime.now().isoformat(),
            "total": len(contacts),
            "sent": sent,
            "failed": failed,
            "records": log_records,
        }, f, ensure_ascii=False, indent=2)

    # Also merge into daily log for stats
    daily_log_path = log_dir / f"daily_{today}.json"
    existing = []
    if daily_log_path.exists():
        try:
            with open(daily_log_path, "r", encoding="utf-8") as f:
                existing = json.load(f)
        except:
            pass
    existing.extend(log_records)
    with open(daily_log_path, "w", encoding="utf-8") as f:
        json.dump(existing, f, ensure_ascii=False, indent=2)

    print(f"\n{'='*65}")
    print(f"  DONE — Sent: {sent} | Failed: {failed} | Total: {len(contacts)}")
    print(f"  Log saved: {batch_log_path}")
    print(f"{'='*65}\n")


def _connect_smtp(host, port, user, password, use_ssl=True, ip_fallbacks=None):
    """Connect to SMTP with DNS retry + optional IP fallback."""
    if ip_fallbacks is None:
        ip_fallbacks = []

    server = None
    for attempt in range(3):
        try:
            if use_ssl:
                server = smtplib.SMTP_SSL(host, port, timeout=30)
            else:
                server = smtplib.SMTP(host, port, timeout=30)
                server.starttls()
            server.login(user, password)
            print("SMTP connected\n")
            return server
        except (socket.gaierror, OSError) as e:
            print(f"  DNS attempt {attempt+1} failed: {e}")
            if attempt < 2:
                time.sleep(2)
                continue
            # Fallback: try direct IP
            for ip in ip_fallbacks:
                try:
                    print(f"  Trying direct IP: {ip}...")
                    if use_ssl:
                        server = smtplib.SMTP_SSL(ip, port, timeout=30)
                    else:
                        server = smtplib.SMTP(ip, port, timeout=30)
                        server.starttls()
                    server.login(user, password)
                    print(f"SMTP connected via {ip}\n")
                    return server
                except Exception as e2:
                    print(f"  IP {ip} failed: {e2}")
        except Exception as e:
            print(f"SMTP connection failed: {e}")
            return None

    print("All SMTP connection attempts failed")
    return None


if __name__ == "__main__":
    import sys
    sys.stdout.reconfigure(encoding='utf-8')
    main()
