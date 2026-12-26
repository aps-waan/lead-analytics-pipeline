"""
Automated Outreach Email Sender for Australian Agencies
-------------------------------------------------------
Reads extracted agencies from au_digital_agencies_report.xlsx, personalizes
an HTML + plain-text partnership email from Rank Spiders, attaches
RankSpiders_Growth_Proposal_v21.pptx, and sends via Gmail SMTP with rate
limiting and a persistent sent-log (outreach_sent_log.csv) to prevent
duplicate sends.

Default mode is --dry-run (safe preview). Pass --send to actually send.
"""

from __future__ import annotations

import argparse
import csv
import html
import os
import smtplib
import time
from datetime import datetime
from email.message import EmailMessage
from typing import Dict, List, Set, Tuple

import openpyxl
import requests

BAD_EMAIL_DOMAINS = {
    "clearbit.com",
    "example.com",
    "domain.com",
    "sentry.io",
    "wixpress.com",
    "test.com",
}

BAD_EMAIL_PREFIXES = (
    "noreply@",
    "no-reply@",
    "donotreply@",
    "mailer-daemon@",
)


def load_dotenv(path: str = ".env") -> None:
    """Load key=value pairs from .env into os.environ if not already set."""
    if not os.path.exists(path):
        return
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                k, v = line.split("=", 1)
                os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))


def is_valid_outreach_email(email: str) -> bool:
    """Filter out empty, malformed, or placeholder/system emails."""
    if not email:
        return False
    e = email.strip().lower()
    if "@" not in e or "." not in e.split("@", 1)[1]:
        return False
    if e.startswith(BAD_EMAIL_PREFIXES):
        return False
    domain = e.split("@", 1)[1]
    if domain in BAD_EMAIL_DOMAINS:
        return False
    return True


def clean_company_name(raw_name: str) -> str:
    """Extract a clean short company name for natural email greetings."""
    name = (raw_name or "").strip()
    for sep in (" | ", " - ", " – ", " — "):
        if sep in name:
            left = name.split(sep, 1)[0].strip()
            if len(left) >= 3:
                return left
    return name


def _header_index_map(ws) -> Dict[str, int]:
    """Map normalized lowercase header names to 0-based column indices."""
    headers = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
    return {
        str(h).strip().lower(): idx
        for idx, h in enumerate(headers)
        if h is not None and str(h).strip()
    }


def _cell(row: Tuple, idx_map: Dict[str, int], *names: str, default: str = "") -> str:
    """Return stripped string value for the first matching header name."""
    for name in names:
        idx = idx_map.get(name.lower())
        if idx is not None and idx < len(row) and row[idx] is not None:
            return str(row[idx]).strip()
    return default


def load_recipients(excel_path: str) -> List[Dict[str, str]]:
    """Load agencies with valid emails and their city/rating metadata from Excel."""
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    if "Australian_Agencies" in wb.sheetnames:
        ws_main = wb["Australian_Agencies"]
    else:
        ws_main = wb[wb.sheetnames[0]]
    main_cols = _header_index_map(ws_main)

    details_by_serial: Dict[int, Dict[str, str]] = {}
    det_sheet_name = next(
        (s for s in ("Agency_Details_Summary", "Details_Summary") if s in wb.sheetnames),
        None,
    )
    if det_sheet_name:
        ws_det = wb[det_sheet_name]
        det_cols = _header_index_map(ws_det)
        for row in ws_det.iter_rows(min_row=2, values_only=True):
            if not row or row[0] is None:
                continue
            details_by_serial[int(row[0])] = {
                "city": _cell(row, det_cols, "City", default="").replace(", Australia", "").replace(", Canada", ""),
                "rating": _cell(row, det_cols, "Rating", default=""),
                "reviews": _cell(row, det_cols, "Reviews Count", "Reviews", default=""),
                "website": _cell(row, det_cols, "Website", default=""),
            }

    recipients: List[Dict[str, str]] = []
    seen_emails: Set[str] = set()
    for row in ws_main.iter_rows(min_row=2, values_only=True):
        if not row or row[0] is None:
            continue
        serial = int(row[0])
        raw_company = _cell(row, main_cols, "Agency Name", "Company Name", "Business Name") or str(row[1] or "").strip()
        email = _cell(row, main_cols, "Email") or str(row[2] or "").strip()
        gmb_link = _cell(row, main_cols, "GMB Link", "Google Maps Link")
        phone = _cell(row, main_cols, "Phone Number", "Phone")

        if not is_valid_outreach_email(email):
            continue
        norm_email = email.lower()
        if norm_email in seen_emails:
            continue
        seen_emails.add(norm_email)

        det = details_by_serial.get(serial, {})
        recipients.append(
            {
                "serial": str(serial),
                "company_full": raw_company,
                "company_short": clean_company_name(raw_company),
                "email": email,
                "gmb_link": gmb_link,
                "phone": phone,
                "city": det.get("city", ""),
                "rating": det.get("rating", "4.0+"),
                "reviews": det.get("reviews", "100+"),
            }
        )
    return recipients


def load_sent_emails(log_path: str) -> Set[str]:
    """Read already-sent email addresses from outreach_sent_log.csv."""
    sent: Set[str] = set()
    if not os.path.exists(log_path):
        return sent
    with open(log_path, "r", encoding="utf-8", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            if row.get("status") == "SENT" and row.get("email"):
                sent.add(row["email"].strip().lower())
    return sent


def append_sent_log(log_path: str, rec: Dict[str, str], status: str, error: str = "") -> None:
    """Append send outcome to outreach_sent_log.csv."""
    file_exists = os.path.exists(log_path)
    with open(log_path, "a", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=["timestamp", "serial", "company", "email", "status", "error"],
        )
        if not file_exists:
            writer.writeheader()
        writer.writerow(
            {
                "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "serial": rec["serial"],
                "company": rec["company_short"],
                "email": rec["email"],
                "status": status,
                "error": error,
            }
        )


def build_email_content(
    rec: Dict[str, str],
    banner_src: str = "cid:portfolio_banner",
) -> Tuple[str, str, str]:
    """Build Subject, Plain Text body, and HTML body using Kartik Bhalla's exact template."""
    company = rec["company_short"]

    subject = f"White-Label Partnership Proposal for {company} | Rank Spiders"

    text_body = f"""Hi {company},

What if you could expand your agency’s service portfolio, onboard more clients, and increase profitability without the complexities of hiring and managing an additional in-house team?

I’m Kartik Bhalla, Founder of Rank Spiders, a digital marketing and technology agency specializing in AI-driven marketing and scalable web development solutions.

We are exploring strategic white-label partnerships with digital marketing agencies looking for a reliable execution partner to strengthen their service delivery while maintaining complete ownership of their client relationships and brand identity.

Our Core Expertise

🔹 SEO (Search Engine Optimization)
Technical SEO, On-Page & Off-Page SEO, Local SEO, E-commerce SEO, and strategic link building.

🔹 GEO (Generative Engine Optimization)
Enhancing brand visibility across AI-powered search platforms, including ChatGPT, Gemini, Perplexity, and Google AI Overviews.

🔹 AEO (Answer Engine Optimization)
Optimizing content for featured snippets, conversational search, voice search, and AI-generated answers.

🔹 Social Media Management
Content strategy, creative design, short-form video editing, social media management, audience engagement, and performance analytics.

🔹 Website Design & Development
Custom WordPress websites, Shopify stores, AI-assisted custom development, and scalable web applications using Node.js, Java, and modern technologies.

Why Partner with Rank Spiders?

- 100% white-label delivery under your agency’s brand
- Confidential and NDA-backed collaboration
- Competitive agency-exclusive pricing
- Dedicated project coordination and transparent reporting
- Flexible engagement models and scalable resources
- Complete protection of your client relationships
- Quality-focused execution with streamlined workflows

Whether you are looking to outsource individual projects, manage additional workloads, or establish a long-term strategic delivery partnership, our team can seamlessly integrate into your existing operations.

You focus on acquiring clients and growing your agency. We take care of the execution behind the scenes.

I would be delighted to explore how we can complement your existing capabilities and build a mutually beneficial, long-term partnership.

Would you be available for a brief 15-minute introductory call next week to discuss potential synergies, our portfolio, and white-label pricing?

Book a meet - https://koalendar.com/e/meet-with-rank-spiders

Looking forward to connecting with you.

Warm regards,
Kartik Bhalla
Founder | Rank Spiders
AI-Powered Digital Marketing & Technology Solutions
🌐 www.rankspiders.in
📞 +91 9988357092
📍 Mohali, Punjab, India
"""

    c_html = html.escape(company)

    html_body = f"""\
<!DOCTYPE html>
<html>
<body style="margin:0;padding:0;background-color:#f5f3ff;font-family:Calibri,Arial,sans-serif;color:#1f2937;">
  <div style="max-width:740px;margin:24px auto;background:#ffffff;border:2px solid #7c3aed;border-radius:12px;overflow:hidden;">
    <div style="background:linear-gradient(135deg,#3b0764 0%,#5b21b6 60%,#7c3aed 100%);padding:24px 32px;color:#ffffff;">
      <div style="font-size:22px;font-weight:bold;letter-spacing:0.4px;">Rank Spiders</div>
      <div style="font-size:13px;color:#fde68a;margin-top:4px;font-weight:bold;">AI-Powered Digital Marketing &amp; Technology Solutions</div>
    </div>

    <div style="padding:28px 32px;font-size:15.5px;line-height:1.65;">
      <p style="margin-top:0;">Hi <strong>{c_html}</strong>,</p>
      <p>What if you could expand your agency&rsquo;s service portfolio, onboard more clients, and increase profitability without the complexities of hiring and managing an additional in-house team?</p>
      <p>I&rsquo;m <strong>Kartik Bhalla</strong>, Founder of <strong>Rank Spiders</strong>, a digital marketing and technology agency specializing in AI-driven marketing and scalable web development solutions.</p>
      <p>We are exploring strategic white-label partnerships with digital marketing agencies looking for a reliable execution partner to strengthen their service delivery while maintaining complete ownership of their client relationships and brand identity.</p>

      <h3 style="color:#3b0764;font-size:17px;margin:22px 0 10px 0;border-bottom:2px solid #ede9fe;padding-bottom:6px;">Our Core Expertise</h3>
      <div style="margin-bottom:10px;">
        <strong style="color:#5b21b6;">&#128313; SEO (Search Engine Optimization)</strong><br>
        Technical SEO, On-Page &amp; Off-Page SEO, Local SEO, E-commerce SEO, and strategic link building.
      </div>
      <div style="margin-bottom:10px;">
        <strong style="color:#5b21b6;">&#128313; GEO (Generative Engine Optimization)</strong><br>
        Enhancing brand visibility across AI-powered search platforms, including ChatGPT, Gemini, Perplexity, and Google AI Overviews.
      </div>
      <div style="margin-bottom:10px;">
        <strong style="color:#5b21b6;">&#128313; AEO (Answer Engine Optimization)</strong><br>
        Optimizing content for featured snippets, conversational search, voice search, and AI-generated answers.
      </div>
      <div style="margin-bottom:10px;">
        <strong style="color:#5b21b6;">&#128313; Social Media Management</strong><br>
        Content strategy, creative design, short-form video editing, social media management, audience engagement, and performance analytics.
      </div>
      <div style="margin-bottom:14px;">
        <strong style="color:#5b21b6;">&#128313; Website Design &amp; Development</strong><br>
        Custom WordPress websites, Shopify stores, AI-assisted custom development, and scalable web applications using Node.js, Java, and modern technologies.
      </div>

      <!-- BIG & PROMINENT OUR RESULTS & PORTFOLIO SHOWCASE -->
      <div style="margin:24px 0;padding:20px;background:#faf5ff;border:2px solid #7c3aed;border-radius:12px;text-align:center;">
        <div style="display:inline-block;background:#3b0764;color:#ffffff;border:2px solid #f59e0b;border-radius:999px;padding:8px 24px;font-size:16px;font-weight:bold;letter-spacing:1px;margin-bottom:14px;">
          OUR RESULTS &amp; PORTFOLIO
        </div>
        <div style="font-size:14px;color:#4c1d95;font-weight:bold;margin-bottom:14px;">
          Verified #1 Google Map Pack, #1 Organic &amp; Google AI Overview Citations
        </div>
        <img src="{banner_src}" alt="Rank Spiders - Our Results &amp; Portfolio" style="width:100%;max-width:670px;height:auto;display:block;margin:0 auto;border-radius:10px;border:2px solid #c4b5fd;">
      </div>

      <h3 style="color:#3b0764;font-size:17px;margin:22px 0 10px 0;border-bottom:2px solid #ede9fe;padding-bottom:6px;">Why Partner with Rank Spiders?</h3>
      <ul style="padding-left:20px;margin:10px 0 16px 0;">
        <li>100% white-label delivery under your agency&rsquo;s brand</li>
        <li>Confidential and NDA-backed collaboration</li>
        <li>Competitive agency-exclusive pricing</li>
        <li>Dedicated project coordination and transparent reporting</li>
        <li>Flexible engagement models and scalable resources</li>
        <li>Complete protection of your client relationships</li>
        <li>Quality-focused execution with streamlined workflows</li>
      </ul>

      <p>Whether you are looking to outsource individual projects, manage additional workloads, or establish a long-term strategic delivery partnership, our team can seamlessly integrate into your existing operations.</p>
      <p><strong>You focus on acquiring clients and growing your agency. We take care of the execution behind the scenes.</strong></p>
      <p>I would be delighted to explore how we can complement your existing capabilities and build a mutually beneficial, long-term partnership.</p>
      <p>Would you be available for a brief 15-minute introductory call next week to discuss potential synergies, our portfolio, and white-label pricing?</p>

      <div style="margin:20px 0;text-align:center;">
        <a href="https://koalendar.com/e/meet-with-rank-spiders" style="display:inline-block;background:#5b21b6;color:#ffffff;text-decoration:none;font-weight:bold;font-size:15px;padding:12px 26px;border-radius:8px;border:2px solid #f59e0b;">
          Book a Meet &rarr;
        </a>
        <div style="font-size:13px;color:#6b7280;margin-top:6px;">
          <a href="https://koalendar.com/e/meet-with-rank-spiders" style="color:#5b21b6;">https://koalendar.com/e/meet-with-rank-spiders</a>
        </div>
      </div>

      <p>Looking forward to connecting with you.</p>

      <div style="margin-top:22px;padding-top:16px;border-top:1px solid #e5e7eb;font-size:14px;color:#374151;line-height:1.6;">
        Warm regards,<br>
        <strong style="color:#3b0764;font-size:16px;">Kartik Bhalla</strong><br>
        Founder | Rank Spiders<br>
        AI-Powered Digital Marketing &amp; Technology Solutions<br>
        &#127760; <a href="https://www.rankspiders.in" style="color:#5b21b6;">www.rankspiders.in</a><br>
        &#128222; +91 9988357092<br>
        &#128205; Mohali, Punjab, India
      </div>
    </div>
  </div>
</body>
</html>
"""
    return subject, text_body, html_body


def send_via_gas(
    recipients: List[Dict[str, str]],
    gas_url: str,
    pdf_name: str,
    banner_name: str,
    delay_seconds: int,
    log_path: str,
) -> None:
    """Send personalized emails via deployed Google Apps Script Web App (PDF + PNG)."""
    total = len(recipients)
    for idx, rec in enumerate(recipients, start=1):
        subject, text_body, html_body = build_email_content(rec, banner_src="cid:portfolio_banner")
        payload = {
            "to": rec["email"],
            "subject": subject,
            "textBody": text_body,
            "htmlBody": html_body,
            "pdfName": os.path.basename(pdf_name),
            "pptxName": "RankSpiders_Growth_Proposal_v21.pptx",
            "bannerName": os.path.basename(banner_name),
            "senderName": "Kartik Bhalla | Rank Spiders",
        }
        try:
            resp = requests.post(gas_url, json=payload, timeout=45, allow_redirects=True)
            data = resp.json()
            if data.get("status") == "ok":
                append_sent_log(log_path, rec, "SENT")
                print(
                    f"  [{idx}/{total}] SENT (GAS) -> {rec['company_short']} <{rec['email']}> "
                    f"(pdf={data.get('attached_pdf')}, png={data.get('attached_png')}, "
                    f"banner={data.get('embedded_banner')}, quota_left={data.get('remaining_daily_quota')})"
                )
            else:
                err_msg = data.get("message", resp.text[:200])
                append_sent_log(log_path, rec, "FAILED", err_msg)
                print(f"  [{idx}/{total}] FAILED (GAS) -> {rec['email']} ({err_msg})")
        except Exception as exc:
            append_sent_log(log_path, rec, "FAILED", str(exc))
            print(f"  [{idx}/{total}] FAILED (GAS) -> {rec['email']} ({exc})")

        if idx < total and delay_seconds > 0:
            time.sleep(delay_seconds)


def send_via_smtp(
    recipients: List[Dict[str, str]],
    pptx_path: str,
    banner_path: str,
    sender_email: str,
    app_password: str,
    delay_seconds: int,
    log_path: str,
) -> None:
    """Send personalized emails with inline portfolio banner + PPTX attachment over Gmail SMTP SSL."""
    with open(pptx_path, "rb") as f:
        pptx_bytes = f.read()
    pptx_filename = os.path.basename(pptx_path)

    banner_bytes = b""
    if banner_path and os.path.exists(banner_path):
        with open(banner_path, "rb") as bf:
            banner_bytes = bf.read()

    with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=30) as server:
        server.login(sender_email, app_password)
        total = len(recipients)
        for idx, rec in enumerate(recipients, start=1):
            subject, text_body, html_body = build_email_content(rec, banner_src="cid:portfolio_banner")
            msg = EmailMessage()
            msg["Subject"] = subject
            msg["From"] = f"Rank Spiders <{sender_email}>"
            msg["To"] = rec["email"]
            msg.set_content(text_body)
            msg.add_alternative(html_body, subtype="html")
            if banner_bytes:
                msg.get_payload()[1].add_related(
                    banner_bytes,
                    maintype="image",
                    subtype="png",
                    cid="portfolio_banner",
                    filename="rankspiders_portfolio_banner.png",
                )
                msg.add_attachment(
                    banner_bytes,
                    maintype="image",
                    subtype="png",
                    filename=os.path.basename(banner_path),
                )
            is_pdf = pptx_filename.lower().endswith(".pdf")
            msg.add_attachment(
                pptx_bytes,
                maintype="application",
                subtype="pdf" if is_pdf else "vnd.openxmlformats-officedocument.presentationml.presentation",
                filename=pptx_filename,
            )
            try:
                server.send_message(msg)
                append_sent_log(log_path, rec, "SENT")
                print(f"  [{idx}/{total}] SENT -> {rec['company_short']} <{rec['email']}>")
            except Exception as exc:
                append_sent_log(log_path, rec, "FAILED", str(exc))
                print(f"  [{idx}/{total}] FAILED -> {rec['email']} ({exc})")

            if idx < total and delay_seconds > 0:
                time.sleep(delay_seconds)


def main() -> None:
    load_dotenv()

    parser = argparse.ArgumentParser(
        description="Send personalized Rank Spiders partnership emails with PPTX attachment."
    )
    parser.add_argument(
        "--excel",
        default="au_digital_agencies_report.xlsx",
        help="Input Excel file (default: au_digital_agencies_report.xlsx)",
    )
    parser.add_argument(
        "--attachment",
        default="rankspiders_proposal.pdf",
        help="Proposal PDF/PPTX file to attach (default: rankspiders_proposal.pdf)",
    )
    parser.add_argument(
        "--banner",
        default="rankspiders_portfolio_banner.png",
        help="Inline portfolio banner image (default: rankspiders_portfolio_banner.png)",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=0,
        help="Max emails to process in this run (0 = all unsent valid emails)",
    )
    parser.add_argument(
        "--delay",
        type=int,
        default=15,
        help="Seconds to wait between sends (default: 15)",
    )
    parser.add_argument(
        "--send",
        action="store_true",
        help="Actually send emails via Gmail SMTP (omit for safe --dry-run preview)",
    )
    parser.add_argument(
        "--log",
        default="outreach_sent_log.csv",
        help="CSV log file to avoid duplicate sends (default: outreach_sent_log.csv)",
    )
    parser.add_argument(
        "--test-to",
        default="",
        help="Send a single test email to this address (does not log to outreach_sent_log.csv)",
    )
    parser.add_argument(
        "--gas-url",
        default=os.environ.get("OUTREACH_GAS_URL", ""),
        help="Google Apps Script Web App URL (alternative to Gmail SMTP; no App Password needed)",
    )
    args = parser.parse_args()

    if not os.path.exists(args.excel):
        raise FileNotFoundError(f"Excel file not found: {args.excel}")
    if not args.gas_url and args.send and not os.path.exists(args.attachment):
        raise FileNotFoundError(f"Attachment not found: {args.attachment}")

    all_recipients = load_recipients(args.excel)

    if args.test_to:
        sample_rec = dict(all_recipients[0]) if all_recipients else {
            "serial": "0",
            "company_full": "Test Agency",
            "company_short": "Test Agency",
            "email": args.test_to.strip(),
            "gmb_link": "",
            "phone": "",
            "city": "Sydney",
            "rating": "4.9",
            "reviews": "120",
        }
        sample_rec["email"] = args.test_to.strip()
        if args.gas_url:
            print(f"Sending test email via GAS to {sample_rec['email']}...")
            send_via_gas(
                recipients=[sample_rec],
                gas_url=args.gas_url.strip(),
                pdf_name=args.attachment,
                banner_name=args.banner,
                delay_seconds=0,
                log_path="outreach_test_log.csv",
            )
            return
        sender_email = os.environ.get("SMTP_EMAIL", "").strip()
        app_password = os.environ.get("SMTP_APP_PASSWORD", "").strip()
        if not sender_email or not app_password:
            raise RuntimeError("Missing SMTP_EMAIL/SMTP_APP_PASSWORD in .env (or pass --gas-url)!")
        print(f"Sending test email via SMTP to {sample_rec['email']} from {sender_email}...")
        send_via_smtp(
            recipients=[sample_rec],
            pptx_path=args.attachment,
            banner_path=args.banner,
            sender_email=sender_email,
            app_password=app_password,
            delay_seconds=0,
            log_path="outreach_test_log.csv",
        )
        return
    already_sent = load_sent_emails(args.log)
    pending = [r for r in all_recipients if r["email"].lower() not in already_sent]
    if args.limit > 0:
        pending = pending[: args.limit]

    print(f"Valid unique recipients in Excel: {len(all_recipients)}")
    print(f"Already sent (from {args.log}): {len(already_sent)}")
    print(f"Pending to process this run: {len(pending)}")

    if not pending:
        print("Nothing to send.")
        return

    if not args.send:
        subject, text_body, html_body = build_email_content(pending[0], banner_src=args.banner)
        with open("outreach_preview.html", "w", encoding="utf-8") as f:
            f.write(html_body)
        print("\n=== DRY RUN PREVIEW (No emails sent) ===")
        print(f"Inline + Attached PNG: {args.banner}")
        print(f"Proposal Attachment: {args.attachment}")
        print(f"Sample To: {pending[0]['company_short']} <{pending[0]['email']}>")
        print(f"Subject: {subject}\n")
        print(text_body)
        print("Saved HTML preview to outreach_preview.html")
        print("To send for real, add SMTP_EMAIL & SMTP_APP_PASSWORD to .env and run with --send")
        return

    if args.gas_url:
        print(f"\nSending {len(pending)} emails via Google Apps Script Web App...")
        send_via_gas(
            recipients=pending,
            gas_url=args.gas_url.strip(),
            pdf_name=args.attachment,
            banner_name=args.banner,
            delay_seconds=args.delay,
            log_path=args.log,
        )
        print("\n[DONE] Outreach run finished. Check outreach_sent_log.csv for status.")
        return

    sender_email = os.environ.get("SMTP_EMAIL", "").strip()
    app_password = os.environ.get("SMTP_APP_PASSWORD", "").strip()
    if not sender_email or not app_password:
        raise RuntimeError(
            "Missing SMTP_EMAIL or SMTP_APP_PASSWORD in .env! "
            "Add your Gmail address and 16-character Gmail App Password to .env first."
        )

    print(f"\nSending {len(pending)} emails from {sender_email} with {args.attachment}...")
    send_via_smtp(
        recipients=pending,
        pptx_path=args.attachment,
        banner_path=args.banner,
        sender_email=sender_email,
        app_password=app_password,
        delay_seconds=args.delay,
        log_path=args.log,
    )
    print("\n[DONE] Outreach run finished. Check outreach_sent_log.csv for status.")


if __name__ == "__main__":
    main()
