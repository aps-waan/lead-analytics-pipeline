# lead-analytics-pipeline

End-to-end Python data extraction, enrichment, classification, and outreach pipeline—paired with a self-contained **Leads Tracker** analytics dashboard.

Built to solve a real agency bottleneck: replacing manual Google Maps copy-pasting, website checking, LinkedIn hunting, and scattered spreadsheets with a structured, human-in-the-loop workflow.

---

## Architecture Overview

1. **Data Collection & Enrichment** — Five Python/Selenium workflows extract local & international business leads, audit websites, discover Founder/CEO LinkedIn profiles, and rank high-reply emails.
2. **Cleaning, Scoring & Classification** — Normalizes 5 disparate `.xlsx` / `.csv` schemas into **600+ structured records**, classifies websites (`Modern`, `Old / Outdated`, `No Website`), and deduplicates contacts.
3. **Self-Contained Analytics Dashboard** — A zero-server **Leads Tracker** HTML dashboard with an **Overview** analytics tab (highlighting **86% email coverage** in founder-enrichment vs. **39%** in international leads, website audit breakdown, and top markets) plus dedicated per-workflow tables where a human qualifies leads.
4. **Automated Execution** — Qualified leads are fed into a rate-limited Gmail SMTP outreach pipeline with persistent CSV sent-logging.

---

## Included Scripts (`scripts/`)

| Script | Purpose | Key Output |
|---|---|---|
| `master_gmb_extractor.py` | Searches Google Maps across cities, skips top N results, filters by review count, audits websites + captures screenshots | Multi-sheet `.xlsx` + screenshots |
| `in_marketing_agencies_linkedin_extractor.py` | Crawls About/Team/Founders/Contact pages to extract Founder/CEO names, personal & company LinkedIn URLs, socials, and emails | LinkedIn & B2B `.xlsx` / `.csv` |
| `in_cities_25_emails_extractor.py` | Scrapes Google Maps across cities until reaching a strict quota of unique businesses with valid emails, ranked by reply likelihood | City-wise `.xlsx` / `.csv` |
| `send_outreach_emails.py` | Sends personalized HTML + plain-text emails with attachments via Gmail SMTP, supports `--dry-run`, rate-limiting, and CSV deduplication | `outreach_*_log.csv` |
| `intl_gmb_extractor.py` | Scales GMB extraction & website auditing across major cities in the UK, US, Australia, and Canada | `intl_leads.xlsx` + HTML dashboard |

---

## Dashboard & Workflow Visuals (`linkedin post images/`)

### Dashboard Overview
![Dashboard Overview](linkedin%20post%20images/01-dashboard-overview.png)

### 01 — Google Maps Lead & Website Auditor (`master_gmb_extractor.py`)
![Google Maps Lead & Website Auditor](linkedin%20post%20images/02-google-maps-lead-website-auditor.png)

### 02 — Founder & LinkedIn Enrichment (`in_marketing_agencies_linkedin_extractor.py`)
![Founder & LinkedIn Enrichment](linkedin%20post%20images/03-founder-linkedin-enrichment.png)

### 03 — Quota-Based Email Discovery (`in_cities_25_emails_extractor.py`)
![Quota-Based Email Discovery](linkedin%20post%20images/04-quota-based-email-discovery.png)

### 04 — Automated Email Outreach (`send_outreach_emails.py`)
![Automated Email Outreach](linkedin%20post%20images/05-automated-email-outreach.png)

### 05 — International GMB Lead Extractor (`intl_gmb_extractor.py`)
![International GMB Lead Extractor](linkedin%20post%20images/06-international-gmb-lead-extractor.png)

### Live Tracker Preview (Privacy-Blurred)
![Dashboard International Leads Blurred](linkedin%20post%20images/07-dashboard-intl-leads-blurred.png)

---

## Setup & Usage

```bash
pip install -r requirements.txt
```

1. **Run any extractor**, for example:
   ```bash
   python scripts/master_gmb_extractor.py --query "dentist" --location "Austin, TX" --skip-first 20 --max-reviews 40
   ```
2. **Preview outreach safely (`--dry-run`) before sending**:
   ```bash
   python scripts/send_outreach_emails.py --dry-run
   ```
   *(Set `SMTP_EMAIL` and `SMTP_APP_PASSWORD` in a local `.env` file when ready to send.)*
