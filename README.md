# Email Campaign Builder

> Enterprise email mass-sending system for B2B sales outreach campaigns.
> Designed for personalized, industry-differentiated cold outreach at scale.

---

## Table of Contents

- [System Logic](#system-logic)
- [Quick Start](#quick-start)
- [Prerequisites](#prerequisites)
- [Configuration Requirements](#configuration-requirements)
- [Workflow Overview](#workflow-overview)
- [Architecture](#architecture)
- [Risks & Limitations](#risks--limitations)
- [Anti-Spam Best Practices](#anti-spam-best-practices)
- [FAQ](#faq)
- [License & Disclaimer](#license--disclaimer)
- [Contact](#contact)

---

## System Logic

### What Problem This Solves

Manually sending personalized cold outreach emails to hundreds of prospects is
error-prone, slow, and inconsistent. This system automates the full pipeline
while preserving personalization — each email gets:

- A real person's name (never "Dear Team")
- A local-language greeting for non-English markets
- An industry-specific product positioning
- A randomized subject line (anti-spam clustering)
- A properly formatted HTML body with plain-text fallback
- RFC 5322-compliant headers for deliverability

### Core Design Principles

```
CLIENT REPORT (HTML)
        │
        ▼
   PHASE 1: Parse contacts
   (company, name, email, country, industry tags)
        │
        ▼
   PHASE 1.5: Match industry keywords
   (config-driven: AV/DS, Furniture, etc.)
        │
        ▼
   PHASE 2: Build Excel contact list
   (.xlsx via openpyxl, all English)
        │
        ▼
   PHASE 3: Select industry template
   (different template per industry)
        │
        ▼
   PHASE 4: Upload → Flask API → Preview
   (variable substitution, greeting injection)
        │
        ▼
   PHASE 5: Human review & confirm
   (summary table + sample emails)
        │
        ▼
   PHASE 5.5: Email verification (optional)
   (L1 syntax + L2 MX lookup)
        │
        ▼
   PHASE 6: Send with rate limiting
   (45s interval, 30/batch pause, progress monitoring)
        │
        ▼
   POST-SEND: IMAP Sent sync + log archive
```

### Industry Differentiation Engine

Instead of hardcoding industry types, the system uses a keyword-matching
approach:

1. **User defines industries** in `industry_config.json` with keyword lists.
2. **Contact data** is parsed from client reports (company description, tags).
3. **Keyword matching** determines the best-fit industry profile.
4. **Template selection** routes to the correct HTML template and subject pool.

This means a single installation can serve completely different industries
just by updating the config file — AV, furniture, medical devices, SaaS,
construction materials, etc.

### Rate Limiting & Resilience

| Mechanism | Detail |
|-----------|--------|
| Send interval | 45 seconds between emails |
| Batch pause | 30 emails → 1 minute cooldown |
| Daily cap | 450 (configurable) |
| DNS retry | 3 attempts with 5-second backoff |
| IP fallback | Pre-resolved SMTP IP addresses |
| Resume support | `--start-from N` for crash recovery |
| Progress file | `batch_progress.json` survives restarts |

---

## Quick Start

```bash
# 1. Clone the repository
git clone https://github.com/your-org/email-campaign-builder.git
cd email-campaign-builder/email_sender

# 2. Install dependencies
pip install flask dnspython requests openpyxl

# 3. Configure (see Configuration Requirements below)
cp config.example.json config.json
cp industry_config.example.json industry_config.json
# Edit both files with your credentials and industry keywords.

# 4. Start the server
python server.py

# 5. Open the web UI
# http://localhost:5000
```

---

## Prerequisites

| Requirement | Minimum Version |
|-------------|-----------------|
| Python | 3.8+ |
| pip | Latest |
| SMTP account | Any provider with SSL support |
| IMAP account | Optional, for sent-folder sync |

### Supported SMTP Providers

Tested and confirmed working:
- **Tencent Exmail** (exmail.qq.com) — SSL port 465
- **Gmail / Google Workspace** — requires App Password (2FA must be enabled)
- **Outlook / Office 365** — SSL port 587 with STARTTLS
- **Custom SMTP** — any provider supporting SMTP SSL

If your provider is not listed, the system should still work as long as
standard SMTP SSL / STARTTLS is supported.

---

## Configuration Requirements

### 1. SMTP / IMAP (`config.json`)

```json
{
  "smtp_host": "smtp.your-provider.com",
  "smtp_port": 465,
  "smtp_username": "you@yourcompany.com",
  "smtp_password": "your-app-password",
  "imap_host": "imap.your-provider.com",
  "imap_port": 993,
  "imap_sent_folder": "Sent Messages",
  "sender_name": "Your Name",
  "sender_email": "you@yourcompany.com",
  "company_name": "Your Company",
  "company_website": "https://www.yourcompany.com",
  "phone": "+86 123 4567 8900",
  "position": "Sales Manager",
  "send_interval_seconds": 45,
  "batch_pause_count": 30,
  "daily_max": 450
}
```

### 2. Industry Keywords (`industry_config.json`)

```json
{
  "industries": [
    {
      "key": "example_industry",
      "label": "Example Industry Name",
      "keywords": ["keyword1", "keyword2", "synonym"],
      "subject_pool": [
        "Subject variant 1 for {CompanyShortName}",
        "Subject variant 2 for {CompanyShortName}"
      ],
      "template_file": "example_template.html"
    }
  ]
}
```

### 3. Email Templates

Place HTML templates in `email_sender/templates/`. Requirements:
- **Inline CSS only** (no `<link>`, no `@import`, no external stylesheets).
- Use `{CompanyShortName}`, `{ClientName}`, `{Country}` as placeholders.
- Include `{GREETING}` for the local-language greeting injection point.
- Keep file size under 100 KB for optimal deliverability.

### 4. WeCom Webhook (Optional)

For real-time push notifications during batch sends:
1. Create a group bot in any WeCom group.
2. Copy the webhook URL.
3. Pass it via `--wecom-webhook <URL>` when running batch scripts.

---

## Workflow Overview

The full campaign pipeline has 6 phases (detailed in `SKILL.md`):

| Phase | Action | Output |
|-------|--------|--------|
| 1 | Parse client report HTML | Contact list |
| 1.5 | Match industry keywords + set greeting | Industry profile per contact |
| 2 | Build Excel (.xlsx) | Contact spreadsheet |
| 3 | Select industry templates | Template + subject pool |
| 4 | Upload & preview via API | Rendered preview |
| 5 | Human review & confirm | Go / no-go decision |
| 5.5 | Optional email verification | L1 syntax + L2 MX status |
| 6 | Send with rate limiting + monitoring | Sent + logs |

---

## Architecture

```
┌─────────────────────────────────────────────────────┐
│                    Flask Server (server.py)           │
│                                                       │
│  ┌───────────┐  ┌────────────┐  ┌──────────────────┐ │
│  │ Web UI    │  │ REST API   │  │ Progress Monitor │ │
│  │ / (index) │  │ /api/*     │  │ /progress         │ │
│  └───────────┘  └────────────┘  └──────────────────┘ │
│                                                       │
│  ┌──────────────────────────────────────────────────┐ │
│  │              Email Engine                        │ │
│  │  ┌──────────┐ ┌──────────┐ ┌──────────────────┐ │ │
│  │  │ Template │ │ SMTP     │ │ IMAP Sent Sync   │ │ │
│  │  │ Engine   │ │ Sender   │ │ (optional)       │ │ │
│  │  └──────────┘ └──────────┘ └──────────────────┘ │ │
│  └──────────────────────────────────────────────────┘ │
└─────────────────────────────────────────────────────┘
         │                    │
         ▼                    ▼
┌─────────────────┐  ┌──────────────────┐
│ batch_*.py      │  │ batch_progress   │
│ (standalone)    │  │ .json (shared)   │
└─────────────────┘  └──────────────────┘
```

### Key Components

- **server.py**: Flask application. Serves the web UI, exposes the REST API for
  upload / preview / send, and hosts the `/progress` monitoring dashboard.
- **config.json**: SMTP / IMAP credentials and sender profile. Never commit to
  version control.
- **industry_config.json**: Industry keywords and template mappings. Safe to
  commit (no credentials).
- **batch_*.py**: Standalone scripts for large campaigns. Can be run
  independently of the Flask server. Supports resume and WeCom webhook.
- **batch_progress.json**: Shared progress file written by batch scripts,
  read by the Flask `/progress` page for live monitoring.

---

## Risks & Limitations

### 1. Email Deliverability

**Risk**: Cold outreach emails may land in spam folders, especially when
sending to new domains in high volume.

**Mitigation**:
- Use randomized subject lines (prevents spam-filter fingerprinting).
- Maintain the 45-second interval — sending faster triggers rate limits.
- Personalize every email with real names and localized greetings.
- Include an unsubscribe notice in the email footer.
- Consider warming up new sender addresses (gradually increase volume over
  2–4 weeks).

### 2. Account Suspension

**Risk**: Email providers may suspend accounts that exceed sending limits
or generate spam complaints.

**Mitigation**:
- Respect the daily cap (450 emails default).
- Monitor bounce rates — if exceed 5%, pause the campaign.
- Check your provider's acceptable use policy before large campaigns.
- Use a dedicated sending address, not your primary business email.

### 3. IMAP Visibility

**Risk**: Some providers (e.g., Tencent Exmail, QQ Mail) do not display
IMAP-appended emails in their webmail interface. Sent emails are only visible
through native IMAP clients (Thunderbird, Outlook, Apple Mail).

**Mitigation**: Use an IMAP client to verify sent emails. The webmail "Sent"
folder will remain empty for campaign emails on affected providers.

### 4. Background Task Timeout

**Risk**: Long-running send tasks may be killed by the host environment
(typically ~10 minutes). At 45-second intervals, this limits each run to
about 13 emails.

**Mitigation**: Use `--start-from N` to resume from where the last run
stopped. Break large lists into chunks of ~10–13 recipients per run.

### 5. DNS Reliability

**Risk**: DNS resolution for SMTP hosts may fail intermittently in some
network environments.

**Mitigation**: The system includes 3 retry attempts with 5-second backoff
and a hardcoded IP fallback list for common SMTP providers. Pre-resolve your
SMTP host and add its IPs to the fallback list.

### 6. Legal Compliance

**Risk**: Unsolicited commercial email is regulated in many jurisdictions
(CAN-SPAM Act in the US, GDPR in the EU, CASL in Canada, etc.).

**Mitigation**:
- Only send to business contacts where you have a legitimate interest.
- Include accurate sender information (name, company, physical address).
- Provide a clear opt-out mechanism.
- Research the specific regulations in your target markets.
- **You are solely responsible for compliance.** This tool provides
  technical capability, not legal guidance.

### 7. Data Security

**Risk**: `config.json` contains SMTP credentials in plain text.

**Mitigation**:
- Add `config.json` to `.gitignore` immediately after setup.
- Never commit credentials to version control.
- Use app-specific passwords instead of your primary account password.
- Run the server on localhost only — do not expose to the public internet.

---

## Anti-Spam Best Practices

| Practice | Why |
|----------|-----|
| Randomized subjects | Prevents spam-filter pattern detection |
| Real names in greeting | Signals personalization, not bulk mail |
| Plain-text fallback | Improves deliverability scores |
| Inline CSS only | Gmail strips external stylesheets |
| RFC 5322 headers | Required by Gmail and most providers |
| 45s+ send interval | Avoids provider rate limiting |
| Industry-specific content | Reduces generic-spam appearance |
| Unsubscribe link | Legal requirement in most jurisdictions |

---

## FAQ

**Q: Can I use Gmail for sending?**
A: Yes. Use an App Password (requires 2FA enabled on the Google account).
SMTP server: `smtp.gmail.com`, port `465` (SSL).

**Q: What's the maximum number of emails I can send per day?**
A: The default cap is 450, but this depends on your email provider's limits.
Gmail free: ~500/day. Gmail Workspace: ~2,000/day. Check with your provider.

**Q: Does this support attachments?**
A: Yes. The MIME structure supports attachments via `MIMEBase`. Add files
through the API when setting templates.

**Q: Can I use this without IMAP?**
A: Yes. IMAP is only used for sent-folder sync. You can disable it in the
config without affecting the core send functionality.

**Q: How do I add a new industry?**
A: Add a new entry to `industry_config.json` with keywords, subject pool,
and template file. Create the corresponding HTML template. Restart the server.

**Q: What happens if the server crashes mid-campaign?**
A: Resume with `--start-from N` where N is the last successfully sent
recipient number + 1. The batch progress file preserves the campaign state.

---

## License & Disclaimer

See [LICENSE](LICENSE) for the full MIT license text and legal disclaimer.

**Summary**: This software is provided "as is", without warranty of any kind.
You are solely responsible for:
- Complying with all applicable email marketing laws
- Your email provider's terms of service
- Any consequences arising from your use of this tool

---

## Contact

For questions, suggestions, or support:

- **Barry Chen** — <2471027705@qq.com>
- GitHub Issues: [Open an issue](https://github.com/your-org/email-campaign-builder/issues)

---

*Built for B2B sales teams who value personalization over spam.*
