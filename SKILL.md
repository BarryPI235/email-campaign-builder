---
name: Email Campaign Builder
description: |
  Enterprise email mass-sending system for sales outreach campaigns.
  Handles the full pipeline: reading client HTML reports to extract
  contacts, building industry-differentiated email templates, Excel
  contact import, personalized variable substitution, HTML email with
  inline CSS and plain-text fallback, SMTP sending with rate limiting,
  RFC 5322 compliance, IMAP Sent folder auto-sync, and BCC-free
  verification. Should be used when the user wants to send marketing
  or outreach emails to multiple contacts, mentions "群发", "邮件群发",
  "email campaign", "开发信群发", or provides a client report HTML and
  asks to send emails to those clients.
agent_created: false
---

# Email Campaign Builder

End-to-end workflow for enterprise email mass-sending campaigns.

> **First-time setup required.** Before using this skill, you must configure
> your SMTP/IMAP credentials, company profile, and industry/product keywords.
> See [First-Run Configuration](#first-run-configuration) below.

---

## First-Run Configuration

On first use, guide the user through the following setup. All values are
stored in `config.json` and `templates_config.json` at the project root.

### Step 1 — Company & Sender Profile

```json
{
  "sender_name": "Your Name or Alias",
  "sender_email": "you@yourcompany.com",
  "company_name": "Your Company Ltd.",
  "company_website": "https://www.yourcompany.com",
  "phone": "+86 123 4567 8900",
  "whatsapp": "+86 123 4567 8900",
  "position": "Regional Sales Manager"
}
```

### Step 2 — SMTP / IMAP Credentials

| Setting | Example (Tencent Exmail) | Notes |
|---------|--------------------------|-------|
| SMTP Host | `smtp.exmail.qq.com` | Your email provider's SMTP server |
| SMTP Port | `465` | SSL required |
| SMTP Username | `you@yourcompany.com` | Usually the full email address |
| SMTP Password | `***` | App-specific password recommended |
| IMAP Host | `imap.exmail.qq.com` | For sent-folder sync |
| IMAP Port | `993` | SSL required |
| IMAP Sent Folder | `"Sent Messages"` | Varies by provider (e.g. `"[Gmail]/Sent Mail"`) |

### Step 3 — Industry / Product Keywords

Define your target industries and corresponding product keywords.
This replaces hardcoded industry types with a user-managed mapping.

```json
{
  "industries": [
    {
      "key": "av_ds",
      "label": "AV & Digital Signage",
      "keywords": ["integrator", "AV", "digital signage", "LED display", "pro AV"],
      "subject_pool": [
        "New Interactive Flat Panel Solutions for {CompanyShortName}",
        "Upgrade Your AV Setup with Smart Displays",
        "... more variants ..."
      ],
      "template_file": "av_ds_template.html"
    },
    {
      "key": "furniture",
      "label": "Office Furniture",
      "keywords": ["office furniture", "workplace", "desking", "seating"],
      "subject_pool": [
        "Smart Meeting Room Solutions for {CompanyShortName}",
        "Transform Office Collaboration at {CompanyShortName}",
        "... more variants ..."
      ],
      "template_file": "furniture_template.html"
    }
  ]
}
```

**How it works at runtime:**
1. The system reads each contact's company description / tags from the client report.
2. It matches keywords against the `industries[].keywords` lists.
3. The best-matching industry profile is selected, determining the email template,
   subject line pool, and product positioning.
4. If no industry matches, a generic "fallback" template is used.

---

## Workflow

### Phase 1 — Extract Contacts from Client Report

1. Read the client report HTML file (user provides the path).
2. Parse summary tables and company cards to extract:
   - Company name
   - Contact person name (if unknown, use company short name — NEVER "Team")
   - Position / role
   - Email address (required — skip companies without verified email)
   - Industry tags (matched against configured keyword lists)
   - Country / region
   - Priority (1–5 stars)
   - Phone number
   - Key notes (in English)
3. Skip companies that only have a contact form (no direct email address).

### Phase 1.5 — Greeting Rules (CRITICAL)

**Rule 1 — Always use a real name or company name after "Dear":**
- If contact has a real person name → `Dear {name},`
- If contact unknown → `Dear {CompanyShortName} Team,`
- NEVER: `Dear Team,`, `Dear Sir/Madam,`, `Dear Customer,`

**Rule 2 — Local language greeting for non-English countries:**
Prepend a local greeting line before the English body:

| Country | Greeting | Formality |
|---------|----------|-----------|
| Poland | `Dzień dobry,` | Formal, any time |
| Germany | `Sehr geehrte Damen und Herren,` | Formal |
| Spain | `Estimado/a {name},` | Formal |
| France | `Bonjour,` | Semi-formal |
| Italy | `Gentile {name},` | Formal |
| Hungary | `Tisztelt {name}!` | Formal |
| Czech Republic | `Dobrý den,` | Formal |
| Netherlands | `Beste {name},` | Semi-formal |
| Japan | `{company} 御中` / `{name}様` | Very formal |
| South Korea | `안녕하세요,` | Standard |
| Brazil | `Prezado {name},` | Formal |
| Mexico | `Estimado {name},` | Formal |
| UAE / Middle East | `Dear {name},` | English standard |
| Philippines | `Dear {name},` | English standard |
| India | `Dear {name},` | English standard |

Format: local greeting on its own line → blank line → English body.

Example (Poland, unknown contact):
```
Dzień dobry,

Dear TDC Polska Team,

I'm {sender_firstname} from {company_short}...
```

### Phase 2 — Build Excel Contact List

Use `openpyxl` to create `.xlsx` with columns:

| 公司名 | 联系人 | 职位 | 邮箱 | 行业 | 优先级 | 手机 | 备注 |

Rules:
- **All values in English.** Translate notes before writing.
- Column `邮箱` is the email detection column (matches "邮箱" or "email").
- Use `openpyxl.Workbook()` (not pre-existing template) to avoid format issues.

### Phase 3 — Choose Industry-Differentiated Templates

**Never use one template for all recipients.** Split by industry based on
the configured keyword mapping. Each industry profile points to its own
template file and subject-line pool.

### Phase 4 — Upload and Preview

```python
import requests
BASE = "http://localhost:5000"

# Upload Excel
r = requests.post(f"{BASE}/api/upload", files={"file": open(xlsx_path, "rb")})

# Set template (HTML)
r = requests.post(f"{BASE}/api/template", json={
    "subject": "Your subject with {CompanyShortName}",
    "html_body": "<html>...</html>",
    "plain_body": ""
})

# Preview rendered emails
r = requests.post(f"{BASE}/api/preview")
```

### Phase 5 — Present and Confirm

Show a summary table before sending. Wait for explicit user approval.

### Phase 5.5 — Verify Emails (Optional)

```python
# Single email verification
r = requests.post(f"{BASE}/api/verify", json={"email": "info@example.com"})

# Batch verification (max 100 at a time)
r = requests.post(f"{BASE}/api/verify", json={"emails": ["a@b.com", "c@d.com"]})
```

Verification levels:
- **L1 (syntax)**: Always checked. Strict RFC-compliant regex.
- **L2 (MX)**: DNS MX lookup. `mx_ok=None` on DNS timeout (email still sent, not
  rejected). `mx_ok=False` only if the domain conclusively has no MX record.

### Phase 6 — Send with Monitoring

**Via Flask API** (preferred for in-app sending):
```python
r = requests.post(f"{BASE}/api/send")

# Poll progress every 2 seconds
while True:
    p = requests.get(f"{BASE}/api/progress").json()
    if not p["running"]:
        break
```

**Via standalone batch script** (for large batches with resume support):
```bash
python batch_campaign.py --start-from 27
# With WeCom push (optional):
python batch_campaign.py --start-from 27 --wecom-webhook <URL>
```

---

## Progress Monitoring System

### HTML Dashboard
- URL: `http://localhost:5000/progress`
- Displays progress bar, sent / total, failed count, ETA, live log stream.
- Auto-refreshes every 2 seconds.
- Reads `batch_progress.json` shared file (works for both Flask API and
  standalone scripts).

### Shared Progress File
- `batch_progress.json` at project root.
- Written by standalone batch scripts after each send.
- Read by Flask `/api/progress` endpoint.
- Structure: `{running, name, total, sent, failed, current, pct, updated_at, log[]}`.

### WeCom Webhook Push (Optional)
- Uses enterprise WeChat group robot webhook.
- Built into standalone batch scripts via `--wecom-webhook <URL>`.
- Pushes status update every 5 emails + final completion summary.
- Silently fails if the webhook is unavailable or unconfigured.

**How to get a WeCom Webhook URL:**
1. In any WeCom group → `...` → Group Bot → Add Bot.
2. Copy the webhook URL: `https://qyapi.weixin.qq.com/cgi-bin/webhook/send?key=xxx`.

---

## Standalone Batch Script Pattern

For campaigns where the user provides an Excel file and a specific HTML template:

```python
# batch_<campaign_name>.py
# Features:
# - Parse Excel from a specified row with openpyxl
# - Deduplicate by company + email
# - Read HTML template, replace {Client Name} placeholder
# - Prepend local-language greeting (see greeting table)
# - Random subject from a configurable pool of 20–30 variants
# - SMTP SSL + IMAP APPEND sent-folder sync
# - 45-second interval between sends, batch pause every 30 emails
# - Write batch_progress.json for /progress dashboard
# - Optional WeCom webhook push
# - Support --start-from N for resume after interruption
# - DNS retry (3 attempts) + IP direct-connect fallback
# - Save daily log + campaign-specific log to logs/
```

---

## RFC 5322 Compliance

Auto-generated headers (do not modify):
- `Date` — RFC 5322 format via `email.utils.formatdate(localtime=True)`
- `Message-ID` — `<UUID@your-domain.com>` (configured from sender email domain)
- `Reply-To` — configured sender email

## Email Message Structure

```
MIMEMultipart("mixed")
├── MIMEMultipart("alternative")
│   ├── MIMEText(plain_text, "plain", "utf-8")     ← auto-generated plain-text fallback
│   └── MIMEText(html_content, "html", "utf-8")     ← sanitized HTML (inline CSS only)
└── MIMEBase("application", "octet-stream")          ← attachments (if any)
```

## Signature Format

Every email must include a consistent signature block populated from the
company profile configured during setup:

```
Best regards,
{SENDER_NAME}
{POSITION}, {COMPANY_NAME}
{PHONE} (WhatsApp) | {SENDER_EMAIL} | {COMPANY_WEBSITE}
```

---

## Key Rules (5 Iron Laws)

1. **Configured content language only.** No mixing languages in subject, body,
   or variables. Translate all content to the target language before sending.
2. **Real names only.** Never use generic "Team" or "Sir/Madam". Use company
   short name if the contact person is unknown.
3. **Local greetings for non-English markets.** See the greeting table for
   per-country rules.
4. **Industry-differentiated templates.** Match each contact to the best-fit
   industry profile based on configured keywords. Never use one template for all.
5. **Always preview + confirm before sending.** Show contacts table + sample
   rendered emails and wait for explicit user approval.

## Random Subject Lines

**Never use a single subject for all recipients.** Prepare 20–30 localized
variants per industry and randomly assign one to each contact. This prevents
spam-filter clustering.

```python
import random
random.seed(42)  # reproducible for debugging / audit
for contact in contacts:
    contact["subject"] = random.choice(SUBJECT_POOL)
```

---

## SMTP & IMAP Configuration Reference

| Setting | Default | Description |
|---------|---------|-------------|
| SMTP Host | (configure during setup) | Your email provider's SMTP server |
| SMTP Port | `465` (SSL) | Must use SSL |
| IMAP Host | (configure during setup) | For sent-folder sync |
| IMAP Port | `993` (SSL) | Must use SSL |
| IMAP Folder | `"Sent Messages"` | Provider-dependent |
| BCC | **None** | Use IMAP sync instead |
| Send Interval | `45 seconds` | Lower values risk rate-limiting |
| Batch Pause | `30 emails → 1 min pause` | Prevents account throttling |
| Daily Max | `450` | Provider and plan dependent |

---

## Project Structure

```
email_sender/
├── server.py                 # Flask backend (API + Web UI + /progress)
├── config.json               # SMTP / IMAP credentials & sender profile
├── industry_config.json      # Industry keywords & template mappings
├── templates/
│   ├── index.html            # Main Web UI
│   ├── progress.html         # Embedded in server.py
│   ├── av_ds_template.html   # Industry-specific HTML templates
│   └── furniture_template.html
├── batch_progress.json       # Shared progress file (runtime)
├── batch_*.py                # Standalone batch scripts
└── logs/
    ├── daily_YYYY-MM-DD.json # Daily send records
    └── <campaign>_<date>.json # Campaign-specific records
```

---

## Known Issues & Workarounds

### 1. Background Task Timeout (~10 minutes)

**Problem**: Long-running batch sends may be killed by the host environment
after approximately 10 minutes. With a 45-second interval, this limits each
run to about 13 emails.

**Workaround**: Use `--start-from N` to resume from where the last run stopped.
Break large batches into runs of ~10–13 emails. Monitor progress via
`/progress` page or WeCom webhook.

### 2. DNS Resolution Failures

**Problem**: Some environments may intermittently fail to resolve the SMTP
hostname.

**Fix**: Implement 3 retry attempts + direct IP-connect fallbacks. Pre-resolve
the SMTP host's IP addresses and hardcode them as a fallback list.

### 3. IMAP APPEND Not Visible in Webmail

**Problem**: Some email providers (notably Tencent Exmail / QQ Mail) do not
display `imap.append()` messages in their web interface. Emails are stored
internally via IMAP but are only visible through native IMAP clients
(Thunderbird, Outlook, Apple Mail, etc.).

**Explanation**: This is a platform-level limitation — the webmail interface
uses a separate internal storage system.

**Workaround**: Keep IMAP sync for record-keeping, but be aware that the
webmail "Sent" folder will appear empty for campaign sends. Use an IMAP
client to verify sent emails.

### 4. Missing Dependencies

**Required Python packages:**

```bash
pip install flask dnspython requests openpyxl
```

Install them into your Python environment before starting the server.

### 5. Flask Server Not Persistent

**Problem**: The Flask server stops when the terminal session ends.

**Workaround**: Start the server at the beginning of each session:

```bash
cd email_sender
python server.py
```

Consider using a process manager (e.g. `tmux`, `screen`, or a systemd service)
for persistent deployments.

---

## Email Version History

### v1 — Plain Text Baseline
- SMTP SSL send via `smtplib.SMTP_SSL`
- Plain text body with `{var}` variable syntax
- BCC to self for send verification
- 5-second send interval

### v2 — Industry Differentiation + Language Enforcement
- Split templates by industry (configurable keyword matching)
- All content forced to a single target language
- Variable syntax: supports both `{var}` and `{{var}}`
- Send interval increased to 45 seconds
- Local-language greeting prepended for non-English countries

### v3 — RFC 5322 Compliance
- Auto `Message-ID: <UUID@domain>` per email
- Auto `Date` via `email.utils.formatdate(localtime=True)`
- Auto `Reply-To` header
- Fixes Gmail 550 5.7.1 rejection (missing Message-ID)

### v4 — HTML Email Support
- `is_html_content()` auto-detects HTML vs plain text
- `sanitize_html()` strips external `<link>` and `@import`
- Only inline CSS allowed (Gmail / Outlook compatible)
- `MIMEMultipart("mixed")` + `MIMEMultipart("alternative")` structure
- Auto plain-text fallback via `strip_html_for_plain()`

### v5 — IMAP Sent-Folder Sync (BCC Removed)
- BCC to self removed
- After each SMTP send, `_save_to_sent_folder()` uploads to IMAP
- IMAP APPEND → configured Sent folder, `\Seen` flag, local timezone

### v6 — Email Cleaning + L1 / L2 Verification
- `clean_email()`: strips whitespace, invisible chars (zero-width space,
  BOM, non-breaking space), extracts from `"Name" <email>`, removes internal
  spaces
- `validate_email()`: L1 strict RFC-compliant regex
- `verify_mx()`: L2 DNS MX via dnspython, public DNS servers
- `verify_email()`: full clean → L1 → L2 pipeline
- `/api/verify` endpoint: batch up to 100

### v7 — Batch Resilience + Progress Monitoring
- SMTP DNS 3 retries + IP direct-connect fallback
- `batch_progress.json` shared progress file, Flask `/progress` page with
  live polling
- Optional WeCom webhook push for status updates
- HTML monitoring dashboard: `http://localhost:5000/progress`, 2-second
  auto-refresh
- Batch pause: 30 emails per minute (adjustable)
