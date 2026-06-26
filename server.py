#!/usr/bin/env python3
"""
Enterprise Email Mass Sender — Flask Backend
Supports: Excel import, personalized variables, attachments, rate limiting
"""

import json
import os
import re
import smtplib
import imaplib
import threading
import time
import uuid
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from email.utils import formatdate
from pathlib import Path

from flask import Flask, request, jsonify, send_from_directory, Response
from werkzeug.utils import secure_filename
import openpyxl

# ─── App Setup ─────────────────────────────────────────────
BASE_DIR = Path(__file__).parent
UPLOAD_DIR = BASE_DIR / "uploads"
LOG_DIR = BASE_DIR / "logs"
UPLOAD_DIR.mkdir(exist_ok=True)
LOG_DIR.mkdir(exist_ok=True)

app = Flask(__name__, static_folder=None)

# ─── Global State ──────────────────────────────────────────
send_state = {
    "running": False,
    "stop_requested": False,
    "total": 0,
    "sent": 0,
    "failed": 0,
    "current": "",
    "log": [],
    "task_id": None,
}

contacts_data = []       # parsed Excel rows
contacts_columns = []    # Excel column headers
active_template = {"subject": "", "html_body": "", "plain_body": ""}
attachments_info = []    # list of {filename, path}


# ─── Helpers ───────────────────────────────────────────────
def load_config():
    with open(BASE_DIR / "config.json", "r", encoding="utf-8") as f:
        return json.load(f)


def save_config(cfg):
    with open(BASE_DIR / "config.json", "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2, ensure_ascii=False)


def render_template(template_str, row_dict):
    """Replace {column} or {{column}} placeholders with actual values from row.
    Supports both single-brace {var} and double-brace {{var}} syntax."""
    def replacer(match):
        key = match.group(1).strip()
        return str(row_dict.get(key, match.group(0)))
    return re.sub(r"\{+\s*([^}\s][^}]*?)\s*\}+", replacer, template_str)


def is_html_content(text):
    """Auto-detect if content is HTML (not plain text)."""
    if not text or not text.strip():
        return False
    html_patterns = [
        r"<!DOCTYPE\s+html", r"<html[\s>]", r"<head[\s>]", r"<body[\s>]",
        r"<table[\s>]", r"<div[\s>]", r"<p[\s>]", r"<h[1-6][\s>]",
        r"<a\s+href", r"<img\s+src", r"<span[\s>]", r"<style[\s>]",
        r"<ul[\s>]", r"<ol[\s>]", r"<li[\s>]", r"<br[\s/>]",
        r"<meta\s+charset", r"<meta\s+http-equiv",
        r"<!--", r"&nbsp;", r"&#\d+;",
        r'font-family', r"background-color", r"text-align", r"margin",
    ]
    for pat in html_patterns:
        if re.search(pat, text, re.IGNORECASE):
            return True
    # Check if >50% of content appears to be HTML tags
    tag_count = len(re.findall(r"<[^>]+>", text))
    char_count = len(text.strip())
    if char_count > 0 and tag_count > 3 and tag_count / max(char_count, 1) > 0.02:
        return True
    return False


def strip_html_for_plain(html):
    """Convert HTML to readable plain text for multipart/alternative fallback."""
    text = html
    # Replace block elements with newlines
    for tag in ["</div>", "</p>", "</h1>", "</h2>", "</h3>", "</h4>", "</h5>", "</h6>",
                "</li>", "</tr>", "</table>", "</blockquote>", "<br>", "<br/>", "<br />"]:
        text = re.sub(tag, "\n", text, flags=re.IGNORECASE)
    # Replace <a href="...">text</a> with "text (url)"
    text = re.sub(r'<a[^>]*href=["\']([^"\']+)["\'][^>]*>([^<]*)</a>', r'\2 (\1)', text, flags=re.IGNORECASE)
    # Remove remaining tags
    text = re.sub(r"<[^>]+>", "", text)
    # Decode HTML entities
    text = text.replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">")
    text = text.replace("&quot;", '"').replace("&#39;", "'").replace("&nbsp;", " ")
    # Collapse multiple blank lines
    text = re.sub(r"\n\s*\n\s*\n+", "\n\n", text)
    text = re.sub(r" +", " ", text)
    return text.strip()


def sanitize_html(html):
    """Remove external CSS/remote resources. Inline-only for Gmail compatibility."""
    html = re.sub(r'<link\b[^>]*stylesheet[^>]*>', '', html, flags=re.IGNORECASE)
    html = re.sub(r'@import\s+url\([^)]+\)\s*;?', '', html, flags=re.IGNORECASE)
    html = re.sub(r'@import\s+["\'][^"\']+["\']\s*;?', '', html, flags=re.IGNORECASE)
    return html


def _save_to_sent_folder(msg_bytes, smtp_cfg):
    """Save sent email to IMAP Sent folder so webmail shows it in Sent."""
    try:
        from datetime import timezone, timedelta
        tz_cn = timezone(timedelta(hours=8))
        now_aware = datetime.now(tz_cn)
        imap_host = smtp_cfg.get("imap_host", "imap.exmail.qq.com")
        imap_port = smtp_cfg.get("imap_port", 993)
        imap = imaplib.IMAP4_SSL(imap_host, imap_port, timeout=15)
        imap.login(smtp_cfg["username"], smtp_cfg["password"])
        imap.append('"Sent Messages"', "\\Seen", imaplib.Time2Internaldate(now_aware), msg_bytes)
        imap.logout()
        return True
    except Exception:
        return False


def clean_email(raw):
    """Clean email address: strip garbage chars, extract from angle brackets,
    remove invisible characters, normalize whitespace.

    Handles:
    - Leading/trailing spaces, newlines, tabs
    - "Name" <email@domain> format
    - Zero-width chars: \\u200b \\u200c \\u200d \\ufeff
    - Non-breaking space \\u00a0
    - Multiple @ (only keep last)
    """
    if not raw:
        return ""
    s = str(raw)
    # Remove zero-width and invisible chars
    for ch in ["\u200b", "\u200c", "\u200d", "\u200e", "\u200f", "\ufeff",
               "\u00ad", "\u2000", "\u2001", "\u2002", "\u2003",
               "\u2004", "\u2005", "\u2006", "\u2007", "\u2008",
               "\u2009", "\u200a"]:
        s = s.replace(ch, "")
    # Replace non-breaking space with normal space
    s = s.replace("\u00a0", " ")
    # Strip leading/trailing whitespace + newlines/tabs
    s = s.strip()
    # Extract email from "Name <email@domain>" format
    m = re.search(r"<\s*([^>]+)\s*>", s)
    if m:
        s = m.group(1).strip()
    # If still contains spaces (e.g. "name @ domain.com"), try removing spaces
    s = re.sub(r"\s+", "", s)
    return s


def validate_email(email_str):
    """L1: Strict syntax validation. Returns True if email format is valid."""
    if not email_str:
        return False
    # RFC 5322 simplified: local@domain.tld
    # Local part: letters, digits, . _ % + -
    # Domain: letters, digits, . -
    return re.match(
        r"^[a-zA-Z0-9][a-zA-Z0-9._%+\-]*@[a-zA-Z0-9][a-zA-Z0-9.\-]*\.[a-zA-Z]{2,}$",
        email_str
    ) is not None


def verify_mx(domain, timeout=5):
    """L2: DNS MX record lookup. Returns (has_mx, mx_records_list).

    Uses dnspython for reliable DNS resolution. Falls back to A record
    if no MX found (per RFC 5321, fallback to A is valid).
    Timeout and DNS errors return (None, []) to distinguish from
    "domain has no MX" (which returns False).
    """
    try:
        import dns.resolver
        import dns.exception
        mx_records = []
        try:
            resolver = dns.resolver.Resolver()
            resolver.timeout = timeout
            resolver.lifetime = timeout + 2
            # Use common public DNS as fallback
            resolver.nameservers = ["223.5.5.5", "8.8.8.8", "1.1.1.1"]
            answers = resolver.resolve(domain, "MX")
            for rdata in answers:
                mx_records.append({
                    "priority": rdata.preference,
                    "host": str(rdata.exchange).rstrip("."),
                })
            mx_records.sort(key=lambda x: x["priority"])
        except dns.resolver.NoAnswer:
            pass
        except dns.resolver.NXDOMAIN:
            return False, []
        except (dns.exception.Timeout, dns.resolver.LifetimeTimeout):
            return None, []  # DNS timeout → unknown, not "failed"

        # Fallback: if no MX, check A record (RFC 5321)
        if not mx_records:
            try:
                resolver.resolve(domain, "A")
                mx_records.append({"priority": 0, "host": domain})
            except Exception:
                return False, []

        return True, mx_records
    except ImportError:
        # dnspython not installed, skip MX check
        return None, []
    except Exception:
        return None, []  # unexpected error → unknown


def verify_email(email_str, check_mx=True):
    """Full email verification: clean → L1 syntax → L2 MX.

    Returns dict:
        email:    original input
        clean:    cleaned email
        syntax_ok: L1 result
        mx_ok:     L2 result (True/False/None where None=DNS timeout or error)
        mx_records: list of MX records
        valid:     True if syntax_ok AND (mx_ok is True or mx_ok is None)
        error:     error message if any
    """
    result = {
        "email": email_str,
        "clean": "",
        "syntax_ok": False,
        "mx_ok": None,
        "mx_records": [],
        "valid": False,
        "error": "",
    }

    # Step 1: Clean
    cleaned = clean_email(email_str)
    result["clean"] = cleaned

    if not cleaned:
        result["error"] = "邮箱为空或清洗后为空"
        return result

    # Step 2: L1 Syntax
    if not validate_email(cleaned):
        result["error"] = "邮箱格式无效"
        return result
    result["syntax_ok"] = True

    # Step 3: L2 MX (optional)
    if check_mx:
        domain = cleaned.split("@")[1]
        mx_ok, mx_records = verify_mx(domain)
        result["mx_ok"] = mx_ok
        result["mx_records"] = mx_records
        if mx_ok is False:
            result["error"] = f"域名 {domain} 无MX记录"
            result["valid"] = False
            return result

    result["valid"] = True
    return result


def log(msg, level="info"):
    timestamp = datetime.now().strftime("%H:%M:%S")
    entry = {"time": timestamp, "level": level, "msg": msg}
    send_state["log"].append(entry)
    print(f"[{timestamp}] [{level.upper()}] {msg}")


# ─── API: Config ───────────────────────────────────────────
@app.route("/api/config", methods=["GET", "POST"])
def handle_config():
    if request.method == "GET":
        cfg = load_config()
        # mask password
        if "password" in cfg.get("smtp", {}):
            pwd = cfg["smtp"]["password"]
            cfg["smtp"]["password"] = pwd[:2] + "*" * (len(pwd) - 4) + pwd[-2:] if len(pwd) > 4 else "****"
        return jsonify(cfg)
    else:
        data = request.json
        cfg = load_config()
        for section in data:
            if section in cfg:
                cfg[section].update(data[section])
        save_config(cfg)
        return jsonify({"ok": True})


# ─── API: Verify Email ──────────────────────────────────────
@app.route("/api/verify", methods=["POST"])
def handle_verify():
    """Verify one or more email addresses (L1 syntax + L2 MX).

    Body: {"emails": ["a@b.com", ...]} or {"email": "a@b.com"}
    Optional: {"check_mx": true}  (default: true)
    Returns: {"results": [...], "summary": {total, valid, invalid, mx_failed}}
    """
    data = request.json or {}
    check_mx = data.get("check_mx", True)

    emails = data.get("emails", [])
    if not emails:
        single = data.get("email", "")
        if single:
            emails = [single]

    if not emails:
        return jsonify({"error": "请提供 email 或 emails 参数"}), 400

    # Limit batch size to prevent timeout
    if len(emails) > 100:
        return jsonify({"error": f"单次最多验证 100 个邮箱，当前 {len(emails)} 个"}), 400

    results = []
    for e in emails:
        r = verify_email(e, check_mx=check_mx)
        results.append(r)

    summary = {
        "total": len(results),
        "valid": sum(1 for r in results if r["valid"]),
        "invalid": sum(1 for r in results if not r["valid"] and not r["syntax_ok"]),
        "mx_failed": sum(1 for r in results if r["syntax_ok"] and r["mx_ok"] is False),
        "cleaned": sum(1 for r in results if r["clean"] != r["email"]),
    }

    return jsonify({"results": results, "summary": summary})


# ─── API: Upload Excel ─────────────────────────────────────
@app.route("/api/upload", methods=["POST"])
def handle_upload():
    global contacts_data, contacts_columns

    if "file" not in request.files:
        return jsonify({"error": "未选择文件"}), 400

    file = request.files["file"]
    if not file.filename.endswith((".xlsx", ".xls")):
        return jsonify({"error": "仅支持 .xlsx 或 .xls 格式"}), 400

    filename = secure_filename(file.filename)
    filepath = UPLOAD_DIR / filename
    file.save(filepath)

    try:
        wb = openpyxl.load_workbook(filepath, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return jsonify({"error": "Excel 为空"}), 400

        columns = [str(c).strip() if c else "" for c in rows[0]]
        # validate: must have an email column
        email_col_idx = None
        for i, col in enumerate(columns):
            if "邮箱" in col or "email" in col.lower():
                email_col_idx = i
                break

        if email_col_idx is None:
            return jsonify({"error": "Excel 缺少邮箱列，请确保列名包含「邮箱」或「email」"}), 400

        contacts = []
        cleaned_count = 0
        for row in rows[1:]:
            row_vals = [str(c).strip() if c is not None else "" for c in row]
            raw_email = row_vals[email_col_idx]
            cleaned = clean_email(raw_email)
            if cleaned != raw_email:
                cleaned_count += 1
            if not cleaned or not validate_email(cleaned):
                continue  # skip invalid emails
            row_vals[email_col_idx] = cleaned  # replace with cleaned version
            contact = dict(zip(columns, row_vals))
            contacts.append(contact)

        contacts_data = contacts
        contacts_columns = columns

        return jsonify({
            "ok": True,
            "columns": columns,
            "email_column": columns[email_col_idx],
            "total": len(contacts),
            "cleaned": cleaned_count,
            "contacts": contacts,
            "preview": contacts[:5],
            "filename": filename,
        })
    except Exception as e:
        return jsonify({"error": f"Excel 解析失败: {str(e)}"}), 500


# ─── API: Save Template ────────────────────────────────────
@app.route("/api/template", methods=["POST"])
def handle_template():
    global active_template
    data = request.json
    active_template["subject"] = data.get("subject", "")
    active_template["html_body"] = data.get("html_body", "")
    active_template["plain_body"] = data.get("plain_body", "")
    return jsonify({"ok": True})


# ─── API: Upload Attachment ────────────────────────────────
@app.route("/api/attachment", methods=["POST", "DELETE"])
def handle_attachment():
    global attachments_info

    if request.method == "DELETE":
        attachments_info = []
        return jsonify({"ok": True})

    if "files" not in request.files:
        return jsonify({"error": "未选择附件"}), 400

    uploaded = []
    files = request.files.getlist("files")
    for f in files:
        if f.filename:
            fname = secure_filename(f.filename)
            fpath = UPLOAD_DIR / fname
            f.save(fpath)
            attachments_info.append({"filename": fname, "path": str(fpath)})
            uploaded.append(fname)

    return jsonify({"ok": True, "files": uploaded, "total": len(attachments_info)})


# ─── API: Preview ──────────────────────────────────────────
@app.route("/api/preview", methods=["POST"])
def handle_preview():
    if not contacts_data:
        return jsonify({"error": "请先上传 Excel 名单"}), 400

    preview_count = min(5, len(contacts_data))
    previews = []
    for row in contacts_data[:preview_count]:
        body_raw = render_template(active_template["html_body"] or active_template["plain_body"], row)
        content_type = "html" if is_html_content(body_raw) else "plain"
        previews.append({
            "to": row.get("邮箱", row.get("email", row.get("Email", ""))),
            "subject": render_template(active_template["subject"], row),
            "body": body_raw,
            "content_type": content_type,
        })
    return jsonify({"previews": previews, "total_contacts": len(contacts_data)})


# ─── API: Start Send (background) ──────────────────────────
@app.route("/api/send", methods=["POST"])
def handle_send():
    global send_state

    if not contacts_data:
        return jsonify({"error": "请先上传 Excel 名单"}), 400
    if not active_template["subject"]:
        return jsonify({"error": "请先填写邮件主题"}), 400

    if send_state["running"]:
        return jsonify({"error": "正在发送中，请等待完成或先停止"}), 400

    cfg = load_config()
    send_state.update({
        "running": True,
        "stop_requested": False,
        "total": len(contacts_data),
        "sent": 0,
        "failed": 0,
        "current": "",
        "log": [],
        "task_id": str(uuid.uuid4())[:8],
    })

    thread = threading.Thread(target=_do_send, args=(cfg,), daemon=True)
    thread.start()

    return jsonify({"ok": True, "task_id": send_state["task_id"], "total": send_state["total"]})


def _do_send(cfg):
    smtp_cfg = cfg["smtp"]
    send_cfg = cfg.get("send_settings", {})
    delay = send_cfg.get("delay_seconds", 5)
    batch_size = send_cfg.get("batch_size", 30)
    batch_pause = send_cfg.get("batch_pause_minutes", 10)

    # Derive message-id domain from sender_email
    sender_domain = smtp_cfg["sender_email"].split("@")[1]

    # Check daily limit
    today = datetime.now().strftime("%Y-%m-%d")
    daily_log = LOG_DIR / f"daily_{today}.json"
    sent_today = 0
    if daily_log.exists():
        try:
            with open(daily_log, "r", encoding="utf-8") as f:
                sent_today = len(json.load(f))
        except:
            pass

    max_daily = send_cfg.get("max_daily", 450)
    remaining = max_daily - sent_today
    if remaining <= 0:
        log(f"今日已发送 {sent_today} 封，达到日限额 {max_daily}，停止发送", "error")
        send_state["running"] = False
        return

    effective_total = min(len(contacts_data), remaining)
    if effective_total < len(contacts_data):
        log(f"日限额剩余 {remaining} 封，本次只发送前 {effective_total} 封", "warn")

    log(f"开始发送 {effective_total} 封邮件 | 间隔 {delay}s | 每批 {batch_size} 封 暂停 {batch_pause}min")

    # SMTP connect once
    try:
        if smtp_cfg.get("use_ssl"):
            server = smtplib.SMTP_SSL(smtp_cfg["host"], smtp_cfg["port"], timeout=30)
        else:
            server = smtplib.SMTP(smtp_cfg["host"], smtp_cfg["port"], timeout=30)
            server.starttls()
        server.login(smtp_cfg["username"], smtp_cfg["password"])
        log("SMTP 连接成功")
    except Exception as e:
        log(f"SMTP 连接失败: {str(e)}", "error")
        send_state["running"] = False
        return

    daily_records = []

    try:
        for idx in range(effective_total):
            if send_state["stop_requested"]:
                log("用户请求停止发送")
                break

            contact = contacts_data[idx]
            raw_email = contact.get("邮箱") or contact.get("email") or contact.get("Email")
            to_email = clean_email(raw_email) if raw_email else ""
            if not to_email:
                log(f"第 {idx+1} 个联系人缺少邮箱，跳过", "warn")
                send_state["failed"] += 1
                continue
            if not validate_email(to_email):
                log(f"第 {idx+1} 个联系人邮箱格式无效: {raw_email} → {to_email}，跳过", "warn")
                send_state["failed"] += 1
                continue

            send_state["current"] = f"{to_email} ({idx+1}/{effective_total})"

            # Build message
            msg = MIMEMultipart("mixed")
            sender_name = smtp_cfg.get("sender_name", smtp_cfg["username"])
            msg["From"] = f"{sender_name} <{smtp_cfg['sender_email']}>"
            msg["To"] = to_email
            msg["Subject"] = render_template(active_template["subject"], contact)

            # RFC 5322 required headers
            msg["Date"] = formatdate(localtime=True)
            msg["Message-ID"] = f"<{uuid.uuid4()}@{sender_domain}>"
            msg["Reply-To"] = smtp_cfg["sender_email"]

            # ── Body: auto-detect HTML vs plain ──
            body_source = active_template["html_body"] or active_template["plain_body"]
            rendered_body = render_template(body_source, contact)

            if is_html_content(rendered_body):
                # HTML mode: sanitize + multipart/alternative with plain fallback
                html = sanitize_html(rendered_body)
                body_part = MIMEMultipart("alternative")

                # Plain text fallback (auto-generated)
                plain = active_template.get("plain_body")
                if plain:
                    plain_rendered = render_template(plain, contact)
                else:
                    plain_rendered = strip_html_for_plain(html)
                body_part.attach(MIMEText(plain_rendered, "plain", "utf-8"))

                # HTML main content
                body_part.attach(MIMEText(html, "html", "utf-8"))
                msg.attach(body_part)
            else:
                # Plain text mode
                plain = rendered_body
                msg.attach(MIMEText(plain, "plain", "utf-8"))

            # Attachments
            for att in attachments_info:
                try:
                    with open(att["path"], "rb") as af:
                        part = MIMEBase("application", "octet-stream")
                        part.set_payload(af.read())
                        encoders.encode_base64(part)
                        part.add_header(
                            "Content-Disposition",
                            f'attachment; filename="{att["filename"]}"',
                        )
                        msg.attach(part)
                except Exception as e:
                    log(f"附件 {att['filename']} 添加失败: {e}", "warn")

            # Send
            try:
                server.send_message(msg)
                send_state["sent"] += 1

                # IMAP save to Sent folder
                msg_bytes = msg.as_bytes()
                saved_to_imap = _save_to_sent_folder(msg_bytes, smtp_cfg)
                imap_status = "IMAP已发送同步" if saved_to_imap else "IMAP同步失败"
                log(f"✓ {to_email} 发送成功 ({imap_status})")

                daily_records.append({
                    "time": datetime.now().isoformat(),
                    "to": to_email,
                    "subject": msg["Subject"],
                    "status": "sent",
                })
            except Exception as e:
                send_state["failed"] += 1
                log(f"✗ {to_email} 发送失败: {str(e)}", "error")

                daily_records.append({
                    "time": datetime.now().isoformat(),
                    "to": to_email,
                    "subject": msg["Subject"],
                    "status": "failed",
                    "error": str(e),
                })

            # Delay between emails
            if idx < effective_total - 1:
                time.sleep(delay)

            # Batch pause
            if (idx + 1) % batch_size == 0 and (idx + 1) < effective_total:
                log(f"已发送 {idx+1}/{effective_total}，暂停 {batch_pause} 分钟...")
                # Check stop during pause (poll every 5s)
                for _ in range(int(batch_pause * 60 / 5)):
                    if send_state["stop_requested"]:
                        break
                    time.sleep(5)

    except Exception as e:
        log(f"发送过程异常: {str(e)}", "error")
    finally:
        try:
            server.quit()
        except:
            pass
        send_state["running"] = False
        send_state["current"] = ""
        log(f"发送完成: 成功 {send_state['sent']} / 失败 {send_state['failed']} / 总计 {effective_total}")

        # Save daily log
        if daily_log.exists():
            try:
                with open(daily_log, "r") as f:
                    existing = json.load(f)
            except:
                existing = []
        else:
            existing = []
        existing.extend(daily_records)
        with open(daily_log, "w", encoding="utf-8") as f:
            json.dump(existing, f, ensure_ascii=False, indent=2)


# ─── API: Stop Send ────────────────────────────────────────
@app.route("/api/stop", methods=["POST"])
def handle_stop():
    send_state["stop_requested"] = True
    return jsonify({"ok": True, "msg": "已请求停止，当前正在发送的邮件将继续完成"})


# ─── API: Progress (polling) ───────────────────────────────
@app.route("/api/progress", methods=["GET"])
def handle_progress():
    # Merge Flask send_state + batch_progress.json (from batch_campaign.py)
    result = {
        "running": send_state["running"],
        "total": send_state["total"],
        "sent": send_state["sent"],
        "failed": send_state["failed"],
        "current": send_state["current"],
        "log": send_state["log"][-50:],
        "task_id": send_state["task_id"],
        "source": "flask",
    }
    # If batch script is running (Flask not running but batch file exists)
    batch_file = BASE_DIR / "batch_progress.json"
    if batch_file.exists():
        try:
            with open(batch_file, "r", encoding="utf-8") as f:
                batch = json.load(f)
            # Prefer batch data if Flask is idle
            if not send_state["running"] or batch.get("running"):
                result["running"] = batch.get("running", False)
                result["total"] = batch.get("total", result["total"])
                result["sent"] = batch.get("sent", result["sent"])
                result["failed"] = batch.get("failed", result["failed"])
                result["current"] = batch.get("current", result["current"])
                result["log"] = batch.get("log", [])[-50:]
                result["task_id"] = batch.get("task_id", result["task_id"])
                result["source"] = "batch"
                result["batch_name"] = batch.get("name", "")
        except:
            pass
    return jsonify(result)


# ─── API: Daily Stats ──────────────────────────────────────
@app.route("/api/stats", methods=["GET"])
def handle_stats():
    today = datetime.now().strftime("%Y-%m-%d")
    daily_log = LOG_DIR / f"daily_{today}.json"
    sent_today = 0
    if daily_log.exists():
        try:
            with open(daily_log, "r", encoding="utf-8") as f:
                sent_today = len(json.load(f))
        except:
            pass

    # List all daily logs
    log_files = sorted(LOG_DIR.glob("daily_*.json"), reverse=True)
    history = []
    for lf in log_files[:30]:
        date_str = lf.stem.replace("daily_", "")
        try:
            with open(lf, "r") as f:
                records = json.load(f)
            s = sum(1 for r in records if r.get("status") == "sent")
            f_count = sum(1 for r in records if r.get("status") == "failed")
            history.append({"date": date_str, "sent": s, "failed": f_count, "total": len(records)})
        except:
            pass

    return jsonify({
        "sent_today": sent_today,
        "max_daily": load_config().get("send_settings", {}).get("max_daily", 450),
        "history": history,
    })


# ─── API: SSE Progress Stream ──────────────────────────────
@app.route("/api/progress/stream", methods=["GET"])
def handle_progress_stream():
    def generate():
        last_state = None
        while True:
            current = {
                "running": send_state["running"],
                "total": send_state["total"],
                "sent": send_state["sent"],
                "failed": send_state["failed"],
                "current": send_state["current"],
                "log": send_state["log"][-5:],
            }
            if current != last_state:
                yield f"data: {json.dumps(current, ensure_ascii=False)}\n\n"
                last_state = current.copy()
            if not send_state["running"]:
                yield f"data: {json.dumps(current, ensure_ascii=False)}\n\n"
                break
            time.sleep(0.5)
    return Response(generate(), mimetype="text/event-stream")


# ─── API: Contacts ─────────────────────────────────────────
@app.route("/api/contacts", methods=["GET"])
def handle_contacts():
    return jsonify({
        "total": len(contacts_data),
        "columns": contacts_columns,
        "data": contacts_data,
    })


# ─── Serve Frontend ────────────────────────────────────────
@app.route("/")
def index():
    return send_from_directory(str(BASE_DIR / "templates"), "index.html")


# ─── Progress Monitor Page ──────────────────────────────────
@app.route("/progress")
def progress_page():
    html = r"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>📧 邮件发送进度监控</title>
<style>
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body { font-family: -apple-system, "Segoe UI", "Microsoft YaHei", sans-serif; background: #0f1724; color: #e2e8f0; min-height: 100vh; }
  .header { background: linear-gradient(135deg, #1e3a5f 0%, #0f1724 100%); padding: 24px 32px; border-bottom: 1px solid #1e293b; display: flex; align-items: center; gap: 16px; }
  .header h1 { font-size: 22px; font-weight: 700; }
  .header .live { background: #22c55e; color: #000; font-size: 12px; padding: 3px 10px; border-radius: 10px; font-weight: 600; }
  .stats { display: grid; grid-template-columns: repeat(4, 1fr); gap: 16px; padding: 24px 32px; }
