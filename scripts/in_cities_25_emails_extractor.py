"""
Indian Marketing Agencies Best-Reply Email Extractor (25 Emails Per City)
-----------------------------------------------------------------------
Targets marketing agencies across:
  Delhi, Gurgaon, Mumbai, Chandigarh, Mohali, Punjab, Haryana, Bangalore

For each city, scrapes Google Maps listings across multiple marketing agency
queries until 25 unique agencies WITH valid emails are collected.

Email discovery & ranking:
  1. Checks GMB listing page text/links for any listed email.
  2. Crawls the agency website (homepage + Contact / About / Team / Reach-Us
     pages + JSON-LD + mailto: links + de-obfuscated [at]/(at) patterns).
  3. Falls back to Selenium rendering if requests is blocked or JS-rendered.
  4. Scores every candidate email to pick the ONE with the highest reply chance:
       - Tier 1 (Highest): Personal / Founder / CEO / Partner / Director emails
                           on the agency's own domain (e.g. rohit@agency.in,
                           founder@, ceo@, director@)
       - Tier 2 (High):    Business / Growth / Partnerships / Hello / Contact
                           emails on the agency's own domain (hello@, hi@,
                           contact@, business@, growth@, connect@, sales@, bd@)
       - Tier 3 (Medium):  General info@ / team@ / office@ / mail@ or Gmail/
                           Workspace emails when no custom domain email exists
       - Tier 4 (Low):     hr@, careers@, support@, billing@, admin@ (only used
                           if no better email exists on the entire site)

Outputs:
  - Styled Excel workbook: indian_marketing_agencies_25_per_city.xlsx
      * All_Leads (all ~200 leads with Best Email, Email Quality, All Emails)
      * City_Summary (counts & quality breakdown per city)
      * One tab per city (Delhi, Gurgaon, Mumbai, Chandigarh, Mohali, Punjab,
        Haryana, Bangalore)
  - CSV backup: indian_marketing_agencies_25_per_city.csv
"""

from __future__ import annotations

import argparse
import csv
import html as html_lib
import json
import re
import time
from dataclasses import dataclass
from typing import Dict, List, Optional, Set, Tuple
from urllib.parse import quote_plus, urljoin, urlparse

import openpyxl
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from selenium.common.exceptions import NoSuchElementException, TimeoutException
from selenium.webdriver.common.by import By

from master_gmb_extractor import (
    create_driver,
    parse_rating,
    parse_reviews_count,
    safe_text,
    scroll_results_feed,
)

TARGET_CITIES: List[Tuple[str, List[str]]] = [
    ("Delhi", ["Delhi, India", "New Delhi, India"]),
    ("Gurgaon", ["Gurgaon, Haryana, India", "Gurugram, Haryana, India"]),
    ("Mumbai", ["Mumbai, Maharashtra, India"]),
    ("Chandigarh", ["Chandigarh, India"]),
    ("Mohali", ["Mohali, Punjab, India", "Sahibzada Ajit Singh Nagar, Punjab, India"]),
    ("Punjab", ["Ludhiana, Punjab, India", "Jalandhar, Punjab, India", "Amritsar, Punjab, India", "Patiala, Punjab, India"]),
    ("Haryana", ["Faridabad, Haryana, India", "Panchkula, Haryana, India", "Panipat, Haryana, India", "Karnal, Haryana, India"]),
    ("Bangalore", ["Bengaluru, Karnataka, India", "Bangalore, India"]),
]

DEFAULT_QUERIES: List[str] = [
    "digital marketing agency",
    "marketing agency",
    "performance marketing agency",
    "SEO agency",
    "social media marketing agency",
    "advertising agency",
    "branding agency",
]

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
)

CONTACT_PAGE_KEYWORDS = (
    "contact",
    "reach",
    "touch",
    "about",
    "team",
    "founder",
    "leadership",
    "people",
    "connect",
    "work-with-us",
    "hire",
    "enquiry",
    "inquiry",
)

EMAIL_REGEX = re.compile(r"\b[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}\b")
OBFUSCATED_EMAIL_REGEX = re.compile(
    r"\b([a-zA-Z0-9._%+-]+)\s*(?:\[at\]|\(at\)|\s+at\s+)\s*([a-zA-Z0-9.-]+)\s*(?:\[dot\]|\(dot\)|\.)\s*([a-zA-Z]{2,})\b",
    re.I,
)

HARD_IGNORE_DOMAINS = {
    "example.com", "example.org", "sentry.io", "wixpress.com", "schema.org",
    "w3.org", "googleapis.com", "googleusercontent.com", "cloudflare.com",
    "wordpress.org", "wordpress.com", "gravatar.com", "facebook.com",
    "instagram.com", "linkedin.com", "twitter.com", "youtube.com",
    "godaddy.com", "domain.com", "email.com", "yoursite.com", "company.com",
}

HARD_IGNORE_PREFIXES = (
    "noreply", "no-reply", "donotreply", "do-not-reply", "mailer-daemon",
    "postmaster", "bounce", "notifications", "automated",
)

IGNORE_EXTENSIONS = (
    ".png", ".jpg", ".jpeg", ".gif", ".svg", ".webp", ".ico", ".css", ".js",
    ".woff", ".woff2", ".ttf", ".pdf", ".mp4", ".avif",
)

FREE_EMAIL_DOMAINS = {
    "gmail.com", "yahoo.com", "yahoo.in", "outlook.com", "hotmail.com",
    "rediffmail.com", "proton.me", "protonmail.com", "icloud.com", "live.com",
}

TIER1_PREFIXES = {
    "founder", "cofounder", "co-founder", "ceo", "md", "director",
    "partner", "owner", "principal", "president", "chief",
}

TIER2_PREFIXES = {
    "hello", "hi", "hey", "contact", "business", "newbiz", "newbusiness",
    "growth", "connect", "talk", "bd", "sales", "partnerships", "partner",
    "collab", "collaborate", "work", "projects", "project", "client",
    "clients", "inquiry", "enquiry", "inquiries", "enquiries", "reach",
    "marketing", "agency", "studio", "letstalk", "getintouch", "speak",
}

TIER3_PREFIXES = {
    "info", "team", "office", "mail", "desk", "general", "welcome", "corp",
}

LOW_REPLY_PREFIXES = {
    "hr", "career", "careers", "job", "jobs", "hiring", "intern", "internship",
    "internships", "recruit", "recruitment", "talent", "resume", "cv",
    "support", "help", "helpdesk", "care", "customercare", "service",
    "billing", "accounts", "account", "finance", "invoice", "invoices",
    "legal", "privacy", "compliance", "dmca", "abuse", "security",
    "webmaster", "admin", "press", "media", "feedback",
}


@dataclass
class AgencyEmailLead:
    serial_number: int
    city: str
    agency_name: str
    best_email: str
    email_tier: str
    all_emails: str
    email_source: str
    phone: str
    website: str
    gmb_link: str
    category: str
    rating: float
    reviews_count: int
    address: str


def _normalize_domain(url_or_domain: str) -> str:
    if not url_or_domain:
        return ""
    if "://" in url_or_domain:
        netloc = urlparse(url_or_domain).netloc.lower()
    else:
        netloc = url_or_domain.lower()
    return netloc.lstrip("www.").split(":")[0]


def _is_valid_email(email: str) -> bool:
    e = email.strip().lower()
    if "@" not in e or len(e) > 100:
        return False
    local, domain = e.split("@", 1)
    if not local or not domain or "." not in domain:
        return False
    if any(e.endswith(ext) for ext in IGNORE_EXTENSIONS):
        return False
    if any(bad in domain for bad in HARD_IGNORE_DOMAINS):
        return False
    if any(local.startswith(p) for p in HARD_IGNORE_PREFIXES):
        return False
    if re.match(r"^\d+x\d+", local) or len(domain.split(".")[-1]) < 2:
        return False
    return True


def extract_emails_from_text(raw_text: str) -> List[str]:
    """Extract and deduplicate valid emails from HTML or plain text."""
    if not raw_text:
        return []
    decoded = html_lib.unescape(raw_text)
    found: List[str] = []
    seen: Set[str] = set()

    # 1. Explicit mailto: links first
    for m in re.findall(r"mailto:([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})", decoded, re.I):
        em = m.strip().rstrip(".,;:")
        if _is_valid_email(em) and em.lower() not in seen:
            seen.add(em.lower())
            found.append(em)

    # 2. Standard email regex
    for m in EMAIL_REGEX.findall(decoded):
        em = m.strip().rstrip(".,;:")
        if _is_valid_email(em) and em.lower() not in seen:
            seen.add(em.lower())
            found.append(em)

    # 3. Obfuscated emails like name [at] agency [dot] com
    for local, dom, tld in OBFUSCATED_EMAIL_REGEX.findall(decoded):
        em = f"{local}@{dom}.{tld}".strip()
        if _is_valid_email(em) and em.lower() not in seen:
            seen.add(em.lower())
            found.append(em)

    return found


def score_email(email: str, website_domain: str) -> Tuple[int, str]:
    """
    Score an email for reply likelihood (higher = better chance of reply).
    Returns (score, tier_label).
    """
    e = email.strip().lower()
    local, domain = e.split("@", 1)
    local_clean = re.sub(r"[^a-z0-9]", "", local)

    domain_match = bool(
        website_domain and (domain == website_domain or domain.endswith("." + website_domain) or website_domain.endswith("." + domain))
    )
    is_free = domain in FREE_EMAIL_DOMAINS

    # Check low-reply prefixes first
    if local_clean in LOW_REPLY_PREFIXES or any(local.startswith(p + ".") or local.startswith(p + "-") for p in LOW_REPLY_PREFIXES):
        return (15 if domain_match else 5, "Low-Reply (HR/Support/Admin)")

    score = 0
    if domain_match:
        score += 40
    elif is_free:
        score += 15
    else:
        score += 10

    if local_clean in TIER1_PREFIXES or any(t in local_clean for t in ("founder", "ceo", "director")):
        return (score + 60, "Tier 1 - Founder / Leadership")

    if local_clean in TIER2_PREFIXES:
        return (score + 45, "Tier 2 - Business / Direct Contact")

    if local_clean in TIER3_PREFIXES:
        return (score + 30, "Tier 3 - General Info")

    # Likely a personal name email (e.g., rohit@agency.com or rahul.sharma@agency.com)
    if re.match(r"^[a-z]{2,15}(?:[._-][a-z]{2,15})?$", local) and not any(ch.isdigit() for ch in local):
        if domain_match:
            return (score + 55, "Tier 1 - Personal / Team Member")
        if is_free:
            return (score + 25, "Tier 3 - Personal Gmail/Webmail")

    return (score + 20, "Tier 3 - General")


def pick_best_email(candidates: List[str], website_url: str) -> Tuple[str, str, List[str]]:
    """Rank all candidate emails and return (best_email, tier_label, sorted_unique_emails)."""
    if not candidates:
        return "", "", []
    website_domain = _normalize_domain(website_url)
    deduped: Dict[str, str] = {}
    for c in candidates:
        low = c.lower()
        if low not in deduped:
            deduped[low] = c

    ranked = sorted(
        deduped.values(),
        key=lambda em: score_email(em, website_domain)[0],
        reverse=True,
    )
    best = ranked[0]
    _, tier = score_email(best, website_domain)
    return best, tier, ranked


def _fetch_html(url: str, timeout: int = 9) -> str:
    if not url:
        return ""
    try:
        resp = requests.get(
            url,
            headers={
                "User-Agent": USER_AGENT,
                "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
                "Accept-Language": "en-IN,en;q=0.9",
            },
            timeout=timeout,
            allow_redirects=True,
        )
        if resp.status_code < 400 and resp.text:
            return resp.text
    except requests.RequestException:
        pass
    return ""


def _discover_contact_pages(base_url: str, home_html: str, max_pages: int = 6) -> List[str]:
    if not home_html:
        return []
    soup = BeautifulSoup(home_html, "html.parser")
    base_netloc = urlparse(base_url).netloc.lower()
    candidates: List[str] = []
    seen: Set[str] = {base_url.rstrip("/")}

    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        if not href or href.startswith(("#", "mailto:", "tel:", "javascript:")):
            continue
        full = urljoin(base_url, href).split("#")[0].rstrip("/")
        parsed = urlparse(full)
        if parsed.netloc.lower() != base_netloc or full in seen:
            continue
        haystack = f"{parsed.path.lower()} {a.get_text(' ', strip=True).lower()}"
        if any(kw in haystack for kw in CONTACT_PAGE_KEYWORDS):
            seen.add(full)
            candidates.append(full)

    # Prioritize contact / reach-us pages first, then about / team
    candidates.sort(
        key=lambda u: (
            0 if any(k in u.lower() for k in ("contact", "reach", "touch")) else
            1 if any(k in u.lower() for k in ("team", "founder", "leadership")) else 2
        )
    )
    # Also probe common /contact and /contact-us paths if not already linked
    root = f"{urlparse(base_url).scheme}://{urlparse(base_url).netloc}"
    for common in ("/contact", "/contact-us", "/about-us"):
        probe = root + common
        if probe not in seen:
            candidates.append(probe)

    return candidates[:max_pages]


def find_best_emails_for_agency(
    driver,
    website_url: str,
    gmb_page_source: str,
) -> Tuple[str, str, str, str]:
    """
    Collect candidate emails from GMB page + agency website (requests + Selenium fallback).
    Returns (best_email, tier_label, all_emails_joined, source_label).
    """
    gmb_emails = extract_emails_from_text(gmb_page_source)
    site_emails: List[str] = []

    if website_url:
        home_html = _fetch_html(website_url)
        if home_html:
            site_emails.extend(extract_emails_from_text(home_html))
            for sub_url in _discover_contact_pages(website_url, home_html, max_pages=6):
                sub_html = _fetch_html(sub_url)
                if sub_html:
                    site_emails.extend(extract_emails_from_text(sub_html))
                # Stop early if we already found a Tier 1 or Tier 2 domain-matched email
                if site_emails:
                    best_so_far, tier_so_far, _ = pick_best_email(site_emails, website_url)
                    if tier_so_far.startswith(("Tier 1", "Tier 2")) and len(site_emails) >= 2:
                        break
        else:
            # Selenium fallback when requests is blocked or site is JS-rendered
            try:
                driver.set_page_load_timeout(12)
                driver.get(website_url)
                time.sleep(2.5)
                site_emails.extend(extract_emails_from_text(driver.page_source))
            except Exception:
                pass

    all_candidates = site_emails + gmb_emails
    if not all_candidates:
        return "", "", "", ""

    best, tier, ranked = pick_best_email(all_candidates, website_url)
    if best in site_emails and best in gmb_emails:
        source = "Website + GMB"
    elif best in site_emails:
        source = "Website"
    else:
        source = "GMB"

    return best, tier, " | ".join(ranked[:8]), source


def scrape_city_target(
    driver,
    city_label: str,
    search_locations: List[str],
    queries: List[str],
    target_emails: int,
    seen_agencies: Set[Tuple[str, str]],
    seen_emails: Set[str],
    on_lead_callback=None,
) -> List[AgencyEmailLead]:
    """Scrape a city until `target_emails` unique agencies with valid emails are found."""
    city_leads: List[AgencyEmailLead] = []
    seen_gmb_urls: Set[str] = set()

    print(f"\n==================== {city_label.upper()} (Target: {target_emails} emails) ====================")

    for loc in search_locations:
        if len(city_leads) >= target_emails:
            break
        for query in queries:
            if len(city_leads) >= target_emails:
                break

            search_phrase = f"{query} in {loc}"
            print(f"[Search] {search_phrase}")
            try:
                driver.get(f"https://www.google.com/maps/search/{quote_plus(search_phrase)}")
                time.sleep(3)
                gmb_links = scroll_results_feed(driver, target_count=45)
            except Exception as exc:
                print(f"  [Warn] Search failed: {exc}")
                continue

            print(f"  Found {len(gmb_links)} listings")
            for gmb_url in gmb_links:
                if len(city_leads) >= target_emails:
                    break
                if gmb_url in seen_gmb_urls:
                    continue
                seen_gmb_urls.add(gmb_url)

                try:
                    driver.get(gmb_url)
                    time.sleep(2.0)

                    name = safe_text(driver, By.CSS_SELECTOR, "h1.DUwDvf")
                    if not name:
                        continue

                    website = ""
                    try:
                        web_el = driver.find_element(By.CSS_SELECTOR, 'a[data-item-id="authority"]')
                        website = web_el.get_attribute("href") or ""
                    except NoSuchElementException:
                        pass

                    dedupe_key = (
                        name.lower().strip(),
                        _normalize_domain(website),
                    )
                    if dedupe_key in seen_agencies:
                        continue

                    gmb_source = driver.page_source or ""
                    phone = ""
                    try:
                        phone_el = driver.find_element(By.CSS_SELECTOR, 'button[data-item-id^="phone:"]')
                        phone = (phone_el.get_attribute("aria-label") or "").replace("Phone:", "").strip()
                    except NoSuchElementException:
                        pass

                    address = ""
                    try:
                        addr_el = driver.find_element(By.CSS_SELECTOR, 'button[data-item-id="address"]')
                        address = (addr_el.get_attribute("aria-label") or "").replace("Address:", "").strip()
                    except NoSuchElementException:
                        pass

                    category = safe_text(driver, By.CSS_SELECTOR, 'button[jsaction*="category"]')
                    rating_text = safe_text(driver, By.CSS_SELECTOR, 'div.F7nice span[aria-hidden="true"]')
                    reviews_text = safe_text(driver, By.CSS_SELECTOR, 'div.F7nice span[aria-label*="review"]')

                    best_email, tier, all_emails, source = find_best_emails_for_agency(
                        driver=driver,
                        website_url=website,
                        gmb_page_source=gmb_source,
                    )

                    if not best_email or best_email.lower() in seen_emails:
                        continue

                    seen_agencies.add(dedupe_key)
                    seen_emails.add(best_email.lower())

                    lead = AgencyEmailLead(
                        serial_number=len(city_leads) + 1,
                        city=city_label,
                        agency_name=name,
                        best_email=best_email,
                        email_tier=tier,
                        all_emails=all_emails,
                        email_source=source,
                        phone=phone,
                        website=website,
                        gmb_link=gmb_url,
                        category=category,
                        rating=parse_rating(rating_text),
                        reviews_count=parse_reviews_count(reviews_text),
                        address=address,
                    )
                    city_leads.append(lead)
                    print(f"  [{len(city_leads)}/{target_emails}] {name} -> {best_email} ({tier})")
                    if on_lead_callback:
                        on_lead_callback(lead)

                except (TimeoutException, Exception) as exc:
                    print(f"  [Warn] Skipped listing: {exc}")
                    continue

    print(f"[Done] {city_label}: collected {len(city_leads)}/{target_emails} emails")
    return city_leads


def _write_leads_sheet(ws, leads: List[AgencyEmailLead], include_city: bool = True) -> None:
    header_fill = PatternFill(start_color="0F2942", end_color="0F2942", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    alt_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
    link_font = Font(name="Calibri", size=10, color="0563C1", underline="single")
    body_font = Font(name="Calibri", size=10, color="1F2937")
    bold_font = Font(name="Calibri", size=10, bold=True, color="0F2942")
    thin_border = Border(
        left=Side(style="thin", color="D1D5DB"),
        right=Side(style="thin", color="D1D5DB"),
        top=Side(style="thin", color="D1D5DB"),
        bottom=Side(style="thin", color="D1D5DB"),
    )

    headers = ["Serial No"]
    if include_city:
        headers.append("City")
    headers.extend([
        "Agency Name",
        "Best Email (Highest Reply Chance)",
        "Email Quality / Tier",
        "All Emails Found",
        "Email Source",
        "Phone",
        "Website",
        "GMB Link",
        "Category",
        "Rating",
        "Reviews",
        "Address",
    ])
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
    ws.row_dimensions[1].height = 28
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"

    website_col = headers.index("Website") + 1
    gmb_col = headers.index("GMB Link") + 1
    email_col = headers.index("Best Email (Highest Reply Chance)") + 1
    rating_col = headers.index("Rating") + 1
    reviews_col = headers.index("Reviews") + 1

    for row_idx, rec in enumerate(leads, start=2):
        row_vals = [row_idx - 1 if include_city else rec.serial_number]
        if include_city:
            row_vals.append(rec.city)
        row_vals.extend([
            rec.agency_name,
            rec.best_email,
            rec.email_tier,
            rec.all_emails,
            rec.email_source,
            rec.phone,
            rec.website,
            rec.gmb_link,
            rec.category,
            rec.rating,
            rec.reviews_count,
            rec.address,
        ])
        ws.append(row_vals)
        for col_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = thin_border
            if row_idx % 2 == 1:
                cell.fill = alt_fill
            if col_idx in (website_col, gmb_col) and isinstance(val, str) and val.startswith("http"):
                cell.hyperlink = val
                cell.font = link_font
            elif col_idx == email_col:
                cell.font = bold_font
            else:
                cell.font = body_font
            cell.alignment = Alignment(
                horizontal="center" if col_idx in (1, rating_col, reviews_col) else "left",
                vertical="center",
                wrap_text=True,
            )

    widths = [10]
    if include_city:
        widths.append(14)
    widths.extend([28, 30, 28, 40, 14, 18, 28, 34, 22, 9, 10, 36])
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w


def export_to_excel(
    all_leads: List[AgencyEmailLead],
    city_order: List[str],
    target_per_city: int,
    output_path: str,
) -> None:
    wb = openpyxl.Workbook()
    ws_all = wb.active
    ws_all.title = "All_Leads"
    _write_leads_sheet(ws_all, all_leads, include_city=True)

    # City Summary sheet
    ws_sum = wb.create_sheet("City_Summary")
    header_fill = PatternFill(start_color="0F2942", end_color="0F2942", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="1F2937")
    thin_border = Border(
        left=Side(style="thin", color="D1D5DB"),
        right=Side(style="thin", color="D1D5DB"),
        top=Side(style="thin", color="D1D5DB"),
        bottom=Side(style="thin", color="D1D5DB"),
    )
    sum_headers = ["City", "Target Emails", "Collected Emails", "Tier 1 (Founder/Personal)", "Tier 2 (Business/Direct)", "Tier 3 / Other"]
    ws_sum.append(sum_headers)
    for col_idx in range(1, len(sum_headers) + 1):
        cell = ws_sum.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    ws_sum.row_dimensions[1].height = 26

    for r_idx, city_name in enumerate(city_order, start=2):
        c_leads = [l for l in all_leads if l.city == city_name]
        t1 = sum(1 for l in c_leads if l.email_tier.startswith("Tier 1"))
        t2 = sum(1 for l in c_leads if l.email_tier.startswith("Tier 2"))
        t3 = len(c_leads) - t1 - t2
        row = [city_name, target_per_city, len(c_leads), t1, t2, t3]
        ws_sum.append(row)
        for col_idx in range(1, len(row) + 1):
            cell = ws_sum.cell(row=r_idx, column=col_idx)
            cell.font = body_font
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="left" if col_idx == 1 else "center", vertical="center")

    for idx, w in enumerate([16, 16, 18, 24, 24, 16], start=1):
        ws_sum.column_dimensions[get_column_letter(idx)].width = w

    # Individual tab per city for the team
    for city_name in city_order:
        c_leads = [l for l in all_leads if l.city == city_name]
        ws_city = wb.create_sheet(city_name[:31])
        _write_leads_sheet(ws_city, c_leads, include_city=False)

    wb.save(output_path)


def export_to_csv(all_leads: List[AgencyEmailLead], csv_path: str) -> None:
    fieldnames = [
        "serial_number", "city", "agency_name", "best_email", "email_tier",
        "all_emails", "email_source", "phone", "website", "gmb_link",
        "category", "rating", "reviews_count", "address",
    ]
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for idx, rec in enumerate(all_leads, start=1):
            row = {k: getattr(rec, k) for k in fieldnames}
            row["serial_number"] = idx
            writer.writerow(row)


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Extract 25 best-reply emails per city for Indian marketing agencies."
    )
    parser.add_argument(
        "--per-city",
        type=int,
        default=25,
        help="Target number of unique emails to collect per city (default: 25).",
    )
    parser.add_argument(
        "--output",
        default="indian_marketing_agencies_25_per_city.xlsx",
        help="Output Excel workbook path.",
    )
    parser.add_argument(
        "--csv",
        default="indian_marketing_agencies_25_per_city.csv",
        help="Output CSV backup path.",
    )
    parser.add_argument(
        "--headless",
        action="store_true",
        help="Run Chrome in headless mode.",
    )
    args = parser.parse_args()

    driver = create_driver(headless=args.headless)
    all_leads: List[AgencyEmailLead] = []
    seen_agencies: Set[Tuple[str, str]] = set()
    seen_emails: Set[str] = set()
    city_order = [c[0] for c in TARGET_CITIES]

    def _save_checkpoint(new_lead: AgencyEmailLead | None = None) -> None:
        if new_lead is not None:
            all_leads.append(new_lead)
        if all_leads:
            export_to_excel(all_leads, city_order, args.per_city, args.output)
            export_to_csv(all_leads, args.csv)

    try:
        for city_label, search_locs in TARGET_CITIES:
            scrape_city_target(
                driver=driver,
                city_label=city_label,
                search_locations=search_locs,
                queries=DEFAULT_QUERIES,
                target_emails=args.per_city,
                seen_agencies=seen_agencies,
                seen_emails=seen_emails,
                on_lead_callback=_save_checkpoint,
            )
    except KeyboardInterrupt:
        print("\n[!] Stopped by user (Ctrl+C). Saving all leads collected so far...")
    finally:
        _save_checkpoint()
        driver.quit()

    print(f"\n[✓] Complete! Saved {len(all_leads)} total agency emails to:")
    print(f"    Excel: {args.output}")
    print(f"    CSV:   {args.csv}")


if __name__ == "__main__":
    main()
