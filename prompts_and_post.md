# LinkedIn Data Extractor Post — Top 5 Scripts & Image Prompts

## LinkedIn Post Copy (Data Analytics Edition)

While working for an agency, I noticed a classic data problem: **we were fighting for leads because our data was scattered, messy, and completely manual.**

People were copy-pasting from Google Maps, clicking websites one by one, hunting for founder LinkedIn profiles, and dumping everything into disconnected sheets with no way to analyze what was actually working.

So I built an end-to-end **data pipeline + analytics tracker** across five Python workflows to automate everything except human judgment:

**1. Data Collection & Enrichment**
- Extracted local & international business data across India, UK, US, Australia, and Canada.
- Crawled company sites to enrich records with Founder/CEO LinkedIn URLs and validated emails.

**2. Cleaning, Scoring & Classification**
- Normalized 5 different raw `.xlsx` / `.csv` schemas into a unified dataset (**600+ structured records**).
- Built rule-based classification to flag `Modern`, `Old / Outdated`, or `No Website` targets, and scored emails by reply likelihood.
- Added deduplication logs so outreach never double-counts a contact.

**3. Self-Contained Analytics Dashboard**
- Built a lightweight **Leads Tracker** with an **Overview analytics view** (email discovery rate by source, website audit breakdown, top markets/cities) and dedicated per-workflow tables.
- Seeing **86% email coverage in the founder-enrichment dataset vs. 39% in the international dataset** immediately showed us where enrichment was paying off and where to focus next.
- A human reviews the signals and marks leads as *Qualified* before any outreach runs.

**4. Automated Execution**
- Qualified leads flow straight into an automated, rate-limited email workflow—turning raw web data into measurable outreach.

Good data analytics isn't just about making charts—it's about turning messy, manual workflows into structured systems people can actually act on.

Swipe through to see the analytics overview, the five workflows, and the live tracker.

What's the messiest manual workflow you've turned into a data pipeline?

#DataAnalytics #Python #DataPipeline #ETL #DataCleaning #Automation #BusinessIntelligence #Dashboard

---

## 5 Image Prompts

### Prompt 1 — GMB Lead & Website Auditor (`master_gmb_extractor.py`)
```text
Clean, modern, high-contrast LinkedIn carousel slide (4:5 portrait) in a sleek dark-slate tech aesthetic (#0F172A background, emerald green #10B981 and cyan #06B6D4 accents, crisp sans-serif typography, clean UI card layout).
Title at top: "01 / GOOGLE MAPS LEAD & WEBSITE AUDITOR"
Subtitle: "master_gmb_extractor.py"
Center visual: a 4-step vertical pipeline diagram with minimalist icons and downward arrows:
1. "Search Google Maps" — Skip top 20 results, filter <= 40 reviews
2. "Audit GMB Profile" — Check Posts, Services & Products
3. "Website Audit + Screenshot" — Classify Modern vs. Old/Outdated
4. "Export" — Multi-sheet Excel + Google Sheets Sync
Bottom badge: "Python + Selenium • 980 Lines • Lead Gen Engine".
Sharp, legible text, balanced spacing, uncluttered SaaS infographic style.
```

### Prompt 2 — Founder & LinkedIn Enrichment (`in_marketing_agencies_linkedin_extractor.py`)
```text
Clean, modern, high-contrast LinkedIn carousel slide (4:5 portrait) in a sleek dark-slate tech aesthetic (#0F172A background, blue #3B82F6 and indigo #6366F1 accents, crisp sans-serif typography, clean UI card layout).
Title at top: "02 / FOUNDER & LINKEDIN ENRICHMENT"
Subtitle: "in_marketing_agencies_linkedin_extractor.py"
Center visual: a 4-step vertical pipeline diagram with minimalist icons and downward arrows:
1. "Discover Agencies" — Google Maps via Selenium
2. "Crawl Key Pages" — Home, About, Team, Founders, Contact
3. "Extract Decision-Makers" — Founder/CEO Name, Personal & Company LinkedIn
4. "Enrich & Export" — Emails, Phones, Socials -> Excel/CSV
Bottom badge: "Python + Selenium • 831 Lines • B2B Enrichment".
Sharp, legible text, balanced spacing, uncluttered SaaS infographic style.
```

### Prompt 3 — Quota-Based Email Discovery (`in_cities_25_emails_extractor.py`)
```text
Clean, modern, high-contrast LinkedIn carousel slide (4:5 portrait) in a sleek dark-slate tech aesthetic (#0F172A background, amber #F59E0B and orange #F97316 accents, crisp sans-serif typography, clean UI card layout).
Title at top: "03 / QUOTA-BASED EMAIL DISCOVERY"
Subtitle: "in_cities_25_emails_extractor.py"
Center visual: a 4-step vertical pipeline diagram with minimalist icons and downward arrows:
1. "Target Cities" — Delhi, Mumbai, Bangalore, Gurgaon & more
2. "Scrape Until Quota" — 25 unique agencies WITH valid emails/city
3. "Deep Crawl" — GMB listing + Contact / About / Team pages
4. "Rank Emails" — Best reply-likelihood scoring -> Excel
Bottom badge: "Python + Selenium • 667 Lines • Email Finder".
Sharp, legible text, balanced spacing, uncluttered SaaS infographic style.
```

### Prompt 4 — Automated Email Outreach (`send_outreach_emails.py`)
```text
Clean, modern, high-contrast LinkedIn carousel slide (4:5 portrait) in a sleek dark-slate tech aesthetic (#0F172A background, violet #8B5CF6 and pink #EC4899 accents, crisp sans-serif typography, clean UI card layout).
Title at top: "04 / AUTOMATED EMAIL OUTREACH"
Subtitle: "send_outreach_emails.py"
Center visual: a 4-step vertical pipeline diagram with minimalist icons and downward arrows:
1. "Load Leads" — Reads extracted .xlsx reports
2. "Personalize" — HTML + plain-text email + PPTX attachment
3. "Safe Mode & Throttle" — --dry-run preview + Gmail SMTP rate limiting
4. "Deduplicate" — Persistent CSV sent-log prevents repeats
Bottom badge: "Python + SMTP • 549 Lines • Outreach Pipeline".
Sharp, legible text, balanced spacing, uncluttered SaaS infographic style.
```

### Prompt 5 — International GMB Lead Extractor (`intl_gmb_extractor.py`)
```text
Clean, modern, high-contrast LinkedIn carousel slide (4:5 portrait) in a sleek dark-slate tech aesthetic (#0F172A background, sky blue #0EA5E9 and emerald #10B981 accents, crisp sans-serif typography, clean UI card layout).
Title at top: "05 / INTERNATIONAL GMB LEAD EXTRACTOR"
Subtitle: "intl_gmb_extractor.py"
Center visual: a 4-step vertical pipeline diagram with minimalist icons and downward arrows:
1. "Target 4 Countries" — UK, US, Australia & Canada cities
2. "Scrape & Filter" — GMB leads + Posts/Services/Products check
3. "Website Audit" — Capture screenshots + Modern vs. Old check
4. "Multi-Channel Export" — Excel, HTML Dashboard & Google Sheets
Bottom badge: "Python + Selenium • 492 Lines • Global Lead Gen".
Sharp, legible text, balanced spacing, uncluttered SaaS infographic style.
```

