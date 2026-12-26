"""
Indian Marketing Agencies LinkedIn, Founder/CEO & Social Media Extractor
------------------------------------------------------------------------
Discovers Indian marketing agencies via Google Maps (Selenium), crawls each
agency's website (homepage, About, Team, Leadership, Founders, Contact pages),
and extracts:
  - Agency LinkedIn URL (linkedin.com/company/...)
  - Founder / CEO Name & Role
  - Founder / CEO LinkedIn URL (linkedin.com/in/...) + Founder Socials
  - Agency Social Media URLs (Instagram, Facebook, X/Twitter, YouTube)
  - Contact Email, Phone, Website, GMB Link, Rating & Reviews

If a Founder / CEO LinkedIn profile is not linked directly on the agency's
website, an optional DuckDuckGo HTML search fallback (--search-founders) looks
up `"<Agency Name>" founder OR CEO site:linkedin.com/in` and
`"<Founder Name>" "<Agency Name>" site:linkedin.com/in`.

Outputs:
  - Styled Excel workbook: indian_marketing_agencies_linkedin.xlsx
  - CSV backup:            indian_marketing_agencies_linkedin.csv
"""

from __future__ import annotations

import argparse
import csv
import html as html_lib
import json
import os
import re
import time
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Set, Tuple
from urllib.parse import parse_qs, quote_plus, unquote, urljoin, urlparse

import openpyxl
import requests
from bs4 import BeautifulSoup
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from selenium.common.exceptions import NoSuchElementException, TimeoutException
from selenium.webdriver.common.by import By

from master_gmb_extractor import (
    create_driver,
    extract_email_from_html,
    parse_rating,
    parse_reviews_count,
    safe_text,
    scroll_results_feed,
)

INDIA_CITIES: List[str] = [
    "Bengaluru, Karnataka, India",
    "Mumbai, Maharashtra, India",
    "Delhi, India",
    "Gurugram, Haryana, India",
    "Noida, Uttar Pradesh, India",
    "Hyderabad, Telangana, India",
    "Pune, Maharashtra, India",
    "Chennai, Tamil Nadu, India",
    "Ahmedabad, Gujarat, India",
    "Kolkata, West Bengal, India",
    "Jaipur, Rajasthan, India",
    "Kochi, Kerala, India",
]

DEFAULT_QUERIES: List[str] = [
    "digital marketing agency",
    "performance marketing agency",
    "SEO agency",
    "social media marketing agency",
    "creative marketing agency",
    "branding and marketing agency",
]

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
)

TEAM_PAGE_KEYWORDS = (
    "about",
    "team",
    "leadership",
    "founder",
    "founders",
    "people",
    "who-we-are",
    "company",
    "management",
    "our-story",
    "contact",
)

FOUNDER_ROLE_RE = re.compile(
    r"\b("
    r"co-?founder|founder|chief executive officer|ceo|managing director|"
    r"founder\s*(?:&|and|/)\s*ceo|ceo\s*(?:&|and|/)\s*founder|"
    r"director|head of growth|principal|partner"
    r")\b",
    re.I,
)

PERSON_NAME_RE = re.compile(r"^[A-Z][a-zA-Z.'-]{1,20}(?:\s+[A-Z][a-zA-Z.'-]{1,20}){1,3}$")

BAD_NAME_WORDS = {
    "about", "agency", "all", "award", "awards", "bangalore", "bengaluru",
    "best", "blog", "brand", "branding", "business", "careers", "case",
    "certified", "chennai", "clients", "company", "contact", "content",
    "creative", "delhi", "digital", "explore", "follow", "founder",
    "founders", "google", "growth", "home", "hyderabad", "india",
    "instagram", "leadership", "leading", "learn", "linkedin", "llp",
    "ltd", "marketing", "media", "meet", "more", "mumbai", "official",
    "our", "partner", "performance", "privacy", "pune", "pvt", "read",
    "services", "social", "story", "team", "terms", "top", "trusted",
    "verified", "view", "watch", "work", "youtube",
}


@dataclass
class AgencySocialRecord:
    serial_number: int
    agency_name: str
    city: str
    query: str
    website: str
    email: str
    phone: str
    gmb_link: str
    gmb_category: str
    rating: float
    reviews_count: int
    address: str
    agency_linkedin: str = ""
    founder_name_role: str = ""
    founder_linkedin: str = ""
    founder_socials: str = ""
    instagram: str = ""
    facebook: str = ""
    twitter_x: str = ""
    youtube: str = ""
    all_socials: str = ""
    notes: str = ""


def _fetch_html(url: str, timeout: int = 8) -> str:
    """Fetch HTML quickly via requests with realistic browser headers."""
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


def _clean_url(url: str) -> str:
    """Normalize social URL by stripping query params and trailing slashes."""
    if not url:
        return ""
    parsed = urlparse(url.strip())
    clean = f"{parsed.scheme or 'https'}://{parsed.netloc}{parsed.path}".rstrip("/")
    return clean


def _is_valid_social_handle(url: str, platform: str) -> bool:
    """Filter out share intents, generic platform links, and noisy paths."""
    low = url.lower()
    noise = (
        "sharer", "share.php", "intent/", "shareArticle", "/hashtag/",
        "/login", "/signup", "/policies", "/privacy", "/help", "/watch?",
        "/p/", "/reel/", "/status/", "linkedin.com/sharing",
    )
    if any(n.lower() in low for n in noise):
        return False
    path = urlparse(low).path.strip("/")
    if not path:
        return False
    if platform == "linkedin_company":
        return path.startswith("company/") and len(path.split("/")) >= 2
    if platform == "linkedin_person":
        return path.startswith("in/") and len(path.split("/")) >= 2
    return True


def extract_categorized_socials(page_html: str) -> Dict[str, List[str]]:
    """Extract categorized social URLs from HTML."""
    results: Dict[str, List[str]] = {
        "linkedin_company": [],
        "linkedin_person": [],
        "instagram": [],
        "facebook": [],
        "twitter_x": [],
        "youtube": [],
    }
    if not page_html:
        return results

    patterns = {
        "linkedin_company": r"https?://(?:[a-z]{2,3}\.)?linkedin\.com/company/[a-zA-Z0-9_.-]+/?",
        "linkedin_person": r"https?://(?:[a-z]{2,3}\.)?linkedin\.com/in/[a-zA-Z0-9_.-]+/?",
        "instagram": r"https?://(?:www\.)?instagram\.com/[a-zA-Z0-9_.]+/?",
        "facebook": r"https?://(?:www\.)?facebook\.com/[a-zA-Z0-9_.-]+/?",
        "twitter_x": r"https?://(?:www\.)?(?:twitter\.com|x\.com)/[a-zA-Z0-9_]+/?",
        "youtube": r"https?://(?:www\.)?youtube\.com/(?:@|channel/|c/)[a-zA-Z0-9_.-]+/?",
    }

    for key, pat in patterns.items():
        seen: Set[str] = set()
        for match in re.findall(pat, page_html, re.I):
            clean = _clean_url(match)
            low = clean.lower()
            if low in seen or not _is_valid_social_handle(clean, key):
                continue
            seen.add(low)
            results[key].append(clean)

    return results


def _looks_like_person_name(text: str) -> bool:
    """Heuristic check for a clean 2-4 word person name."""
    t = re.sub(r"\s+", " ", (text or "").strip())
    if not PERSON_NAME_RE.match(t):
        return False
    words = [w.lower().strip(".") for w in t.split()]
    if any(w in BAD_NAME_WORDS for w in words):
        return False
    return True


def _extract_founders_from_jsonld(soup: BeautifulSoup) -> List[Tuple[str, str, List[str]]]:
    """Extract founder/CEO entries from schema.org JSON-LD blocks if present."""
    found: List[Tuple[str, str, List[str]]] = []
    for script in soup.find_all("script", type="application/ld+json"):
        raw = script.string or script.get_text()
        if not raw:
            continue
        try:
            data = json.loads(raw)
        except (json.JSONDecodeError, TypeError):
            continue

        stack = data if isinstance(data, list) else [data]
        while stack:
            item = stack.pop(0)
            if not isinstance(item, dict):
                continue
            if "@graph" in item and isinstance(item["@graph"], list):
                stack.extend(item["@graph"])
            for key in ("founder", "founders", "employee", "member"):
                val = item.get(key)
                if isinstance(val, dict):
                    val = [val]
                if isinstance(val, list):
                    for person in val:
                        if isinstance(person, dict) and person.get("name"):
                            name = str(person["name"]).strip()
                            role = str(person.get("jobTitle") or key.title()).strip()
                            same_as = person.get("sameAs") or []
                            if isinstance(same_as, str):
                                same_as = [same_as]
                            socials = [s for s in same_as if isinstance(s, str)]
                            if _looks_like_person_name(name):
                                found.append((name, role, socials))
    return found


def extract_founders_and_links(page_html: str) -> List[Tuple[str, str, List[str]]]:
    """
    Scan HTML for Founder / CEO names, roles, and nearby social/LinkedIn links.
    Returns list of (name, role, [social_urls]).
    """
    if not page_html:
        return []
    soup = BeautifulSoup(page_html, "html.parser")
    founders: List[Tuple[str, str, List[str]]] = _extract_founders_from_jsonld(soup)

    # Inspect small containers (cards, list items, sections) mentioning founder/CEO
    for tag in soup.find_all(["div", "section", "article", "li", "figure", "p"]):
        text = tag.get_text(" ", strip=True)
        if not text or len(text) > 450:
            continue
        role_match = FOUNDER_ROLE_RE.search(text)
        if not role_match:
            continue
        role = role_match.group(1).strip()

        # Look for person name in headings/strong/span inside the card
        candidate_name = ""
        for sub in tag.find_all(["h1", "h2", "h3", "h4", "h5", "strong", "b", "span", "p"]):
            sub_txt = re.sub(r"\s+", " ", sub.get_text(" ", strip=True))
            if _looks_like_person_name(sub_txt):
                candidate_name = sub_txt
                break

        # Fallback: check "Name - Founder" or "Name, CEO" patterns in text
        if not candidate_name:
            before_role = text[: role_match.start()].strip(" -–|,:\n\t")
            tail_words = " ".join(before_role.split()[-3:])
            if _looks_like_person_name(tail_words):
                candidate_name = tail_words

        if not candidate_name:
            continue

        card_links: List[str] = []
        for a in tag.find_all("a", href=True):
            href = a["href"].strip()
            if any(d in href.lower() for d in ("linkedin.com/in/", "twitter.com/", "x.com/", "instagram.com/")):
                card_links.append(_clean_url(href))

        founders.append((candidate_name, role, card_links))

    # Deduplicate by lowercase name while merging links
    merged: Dict[str, Tuple[str, str, List[str]]] = {}
    for name, role, links in founders:
        key = name.lower()
        if key not in merged:
            merged[key] = (name, role, list(dict.fromkeys(links)))
        else:
            existing_name, existing_role, existing_links = merged[key]
            combined = list(dict.fromkeys(existing_links + links))
            merged[key] = (existing_name, existing_role, combined)
    return list(merged.values())


def _extract_phone_from_html(page_html: str) -> str:
    """Fallback phone extractor from tel: links."""
    if not page_html:
        return ""
    for raw in re.findall(r'href=["\']tel:([^"\']+)["\']', page_html, re.I):
        cleaned = re.sub(r"[^\d+().\-\s]", "", raw).strip()
        if len(re.sub(r"\D", "", cleaned)) >= 10:
            return cleaned
    return ""


def _discover_internal_pages(base_url: str, home_html: str, max_pages: int = 5) -> List[str]:
    """Find About / Team / Leadership / Founder / Contact URLs on the same domain."""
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
        if any(kw in haystack for kw in TEAM_PAGE_KEYWORDS):
            seen.add(full)
            candidates.append(full)

    # Prioritize team/about/founder pages over contact
    candidates.sort(
        key=lambda u: (
            0 if any(k in u.lower() for k in ("founder", "team", "leadership", "people")) else
            1 if "about" in u.lower() else 2
        )
    )
    return candidates[:max_pages]


def _clean_brand_name(agency_name: str, website_url: str = "") -> str:
    """Strip city suffixes and generic descriptors for cleaner search queries."""
    name = re.split(r"\s*[-|–—:]\s*", agency_name or "")[0].strip()
    name = re.sub(
        r"\b(digital marketing agency|marketing agency|seo agency|pvt\.?\s*ltd\.?|llp|bangalore|bengaluru|mumbai|delhi|hyderabad|pune|chennai|india)\b",
        "",
        name,
        flags=re.I,
    )
    name = re.sub(r"\s+", " ", name).strip()
    if len(name) >= 3:
        return name
    if website_url:
        host = urlparse(website_url).netloc.lower().replace("www.", "")
        return host.split(".")[0]
    return agency_name


def search_ddg_linkedin(query: str) -> Tuple[str, str]:
    """
    Lightweight DuckDuckGo HTML search for LinkedIn URLs when not linked on site.
    Returns (first_linkedin_url, snippet_title).
    """
    search_url = f"https://html.duckduckgo.com/html/?q={quote_plus(query)}"
    try:
        resp = requests.get(
            search_url,
            headers={"User-Agent": USER_AGENT, "Accept-Language": "en-IN,en;q=0.9"},
            timeout=10,
        )
        if resp.status_code < 400 and resp.text:
            soup = BeautifulSoup(resp.text, "html.parser")
            for a in soup.select("a.result__a"):
                href = a.get("href", "")
                if "uddg=" in href:
                    qs = parse_qs(urlparse(href).query)
                    href = unquote(qs.get("uddg", [""])[0])
                if "linkedin.com/" in href.lower():
                    clean = _clean_url(href)
                    if _is_valid_social_handle(clean, "linkedin_person") or _is_valid_social_handle(clean, "linkedin_company"):
                        return clean, a.get_text(" ", strip=True)
    except requests.RequestException:
        pass
    return "", ""


def enrich_agency_from_website(
    agency_name: str,
    website_url: str,
    use_search_fallback: bool = False,
) -> Dict[str, str]:
    """Crawl agency website + internal team/about pages for LinkedIn, founders, and socials."""
    data = {
        "email": "",
        "phone": "",
        "agency_linkedin": "",
        "founder_name_role": "",
        "founder_linkedin": "",
        "founder_socials": "",
        "instagram": "",
        "facebook": "",
        "twitter_x": "",
        "youtube": "",
        "all_socials": "",
        "notes": "",
    }

    if not website_url:
        if use_search_fallback and agency_name:
            comp_li, _ = search_ddg_linkedin(f'"{agency_name}" India site:linkedin.com/company')
            pers_li, pers_title = search_ddg_linkedin(f'"{agency_name}" founder OR CEO India site:linkedin.com/in')
            data["agency_linkedin"] = comp_li
            data["founder_linkedin"] = pers_li
            if pers_title:
                data["founder_name_role"] = pers_title.split("-")[0].strip()
            data["notes"] = "No website; used search fallback"
        return data

    home_html = _fetch_html(website_url)
    if not home_html:
        data["notes"] = "Website unreachable"
        return data

    pages_html = [home_html]
    for sub_url in _discover_internal_pages(website_url, home_html, max_pages=5):
        sub_html = _fetch_html(sub_url)
        if sub_html:
            pages_html.append(sub_html)

    socials_agg: Dict[str, List[str]] = {
        "linkedin_company": [],
        "linkedin_person": [],
        "instagram": [],
        "facebook": [],
        "twitter_x": [],
        "youtube": [],
    }
    founders_found: List[Tuple[str, str, List[str]]] = []

    for html_doc in pages_html:
        if not data["email"]:
            data["email"] = extract_email_from_html(html_doc)
        if not data["phone"]:
            data["phone"] = _extract_phone_from_html(html_doc)
        page_socials = extract_categorized_socials(html_doc)
        for k, urls in page_socials.items():
            for u in urls:
                if u not in socials_agg[k]:
                    socials_agg[k].append(u)
        founders_found.extend(extract_founders_and_links(html_doc))

    data["agency_linkedin"] = socials_agg["linkedin_company"][0] if socials_agg["linkedin_company"] else ""
    data["instagram"] = socials_agg["instagram"][0] if socials_agg["instagram"] else ""
    data["facebook"] = socials_agg["facebook"][0] if socials_agg["facebook"] else ""
    data["twitter_x"] = socials_agg["twitter_x"][0] if socials_agg["twitter_x"] else ""
    data["youtube"] = socials_agg["youtube"][0] if socials_agg["youtube"] else ""

    # Pick primary founder/CEO (prefer ones with a LinkedIn link)
    if founders_found:
        founders_found.sort(
            key=lambda f: (
                0 if any("linkedin.com/in/" in l.lower() for l in f[2]) else 1,
                0 if "founder" in f[1].lower() or "ceo" in f[1].lower() else 1,
            )
        )
        top_name, top_role, top_links = founders_found[0]
        data["founder_name_role"] = f"{top_name} ({top_role})"
        f_li = [l for l in top_links if "linkedin.com/in/" in l.lower()]
        f_other = [l for l in top_links if "linkedin.com/in/" not in l.lower()]
        data["founder_linkedin"] = f_li[0] if f_li else ""
        data["founder_socials"] = " | ".join(f_other)

    if not data["founder_linkedin"] and socials_agg["linkedin_person"]:
        data["founder_linkedin"] = socials_agg["linkedin_person"][0]

    # Optional search fallback for missing Agency LinkedIn or Founder LinkedIn
    notes_parts = []
    brand = _clean_brand_name(agency_name, website_url)
    if use_search_fallback:
        if not data["agency_linkedin"]:
            comp_li, _ = search_ddg_linkedin(f'{brand} marketing agency India site:linkedin.com/company')
            if comp_li:
                data["agency_linkedin"] = comp_li
                notes_parts.append("Agency LI via search")
            time.sleep(0.8)
        if not data["founder_linkedin"]:
            if data["founder_name_role"]:
                f_name = data["founder_name_role"].split("(")[0].strip()
                q = f'"{f_name}" {brand} site:linkedin.com/in'
            else:
                q = f'{brand} founder OR CEO India site:linkedin.com/in'
            pers_li, pers_title = search_ddg_linkedin(q)
            if pers_li:
                data["founder_linkedin"] = pers_li
                if not data["founder_name_role"] and pers_title:
                    data["founder_name_role"] = pers_title.split("-")[0].strip()
                notes_parts.append("Founder LI via search")
            time.sleep(0.8)

    all_list = [
        u for u in (
            data["agency_linkedin"],
            data["instagram"],
            data["facebook"],
            data["twitter_x"],
            data["youtube"],
        ) if u
    ]
    data["all_socials"] = " | ".join(all_list)
    data["notes"] = "; ".join(notes_parts) if notes_parts else "Website crawl"
    return data


def scrape_indian_agencies(
    cities: List[str],
    queries: List[str],
    per_city_limit: int = 15,
    total_limit: int = 100,
    headless: bool = False,
    use_search_fallback: bool = False,
) -> List[AgencySocialRecord]:
    """Scrape Google Maps for Indian marketing agencies and enrich with LinkedIn & socials."""
    driver = create_driver(headless=headless)
    records: List[AgencySocialRecord] = []
    seen_keys: Set[Tuple[str, str]] = set()

    try:
        for city in cities:
            if len(records) >= total_limit:
                break
            city_count = 0
            for query in queries:
                if len(records) >= total_limit or city_count >= per_city_limit:
                    break

                search_phrase = f"{query} in {city}"
                print(f"\n[Search] {search_phrase}")
                driver.get(f"https://www.google.com/maps/search/{quote_plus(search_phrase)}")
                time.sleep(3)

                links = scroll_results_feed(driver, target_count=per_city_limit)
                print(f"  Found {len(links)} GMB listings")

                for gmb_url in links:
                    if len(records) >= total_limit or city_count >= per_city_limit:
                        break
                    try:
                        driver.get(gmb_url)
                        time.sleep(2.2)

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
                            urlparse(website).netloc.lower() if website else "",
                        )
                        if dedupe_key in seen_keys:
                            continue
                        seen_keys.add(dedupe_key)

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

                        enriched = enrich_agency_from_website(
                            agency_name=name,
                            website_url=website,
                            use_search_fallback=use_search_fallback,
                        )

                        rec = AgencySocialRecord(
                            serial_number=len(records) + 1,
                            agency_name=name,
                            city=city,
                            query=query,
                            website=website,
                            email=enriched["email"],
                            phone=phone or enriched["phone"],
                            gmb_link=gmb_url,
                            gmb_category=category,
                            rating=parse_rating(rating_text),
                            reviews_count=parse_reviews_count(reviews_text),
                            address=address,
                            agency_linkedin=enriched["agency_linkedin"],
                            founder_name_role=enriched["founder_name_role"],
                            founder_linkedin=enriched["founder_linkedin"],
                            founder_socials=enriched["founder_socials"],
                            instagram=enriched["instagram"],
                            facebook=enriched["facebook"],
                            twitter_x=enriched["twitter_x"],
                            youtube=enriched["youtube"],
                            all_socials=enriched["all_socials"],
                            notes=enriched["notes"],
                        )
                        records.append(rec)
                        city_count += 1
                        print(
                            f"  [{rec.serial_number}] {name} | "
                            f"Agency LI: {'Yes' if rec.agency_linkedin else 'No'} | "
                            f"Founder: {rec.founder_name_role or 'N/A'} | "
                            f"Founder LI: {'Yes' if rec.founder_linkedin else 'No'}"
                        )
                    except (TimeoutException, Exception) as exc:
                        print(f"  [Warn] Skipped listing due to error: {exc}")
                        continue
    finally:
        driver.quit()

    return records


def export_to_excel(records: List[AgencySocialRecord], output_path: str) -> None:
    """Export collected Indian marketing agency LinkedIn & social leads to styled Excel."""
    wb = openpyxl.Workbook()

    header_fill = PatternFill(start_color="0F2942", end_color="0F2942", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    alt_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
    link_font = Font(name="Calibri", size=10, color="0563C1", underline="single")
    body_font = Font(name="Calibri", size=10, color="1F2937")
    thin_border = Border(
        left=Side(style="thin", color="D1D5DB"),
        right=Side(style="thin", color="D1D5DB"),
        top=Side(style="thin", color="D1D5DB"),
        bottom=Side(style="thin", color="D1D5DB"),
    )

    # Sheet 1: Primary LinkedIn & Socials Sheet
    ws1 = wb.active
    ws1.title = "Agencies_LinkedIn_Leads"
    headers_1 = [
        "Serial No",
        "Agency Name",
        "City",
        "Website",
        "Agency LinkedIn",
        "Founder / CEO Name & Role",
        "Founder / CEO LinkedIn",
        "Founder / CEO Socials",
        "Instagram",
        "Facebook",
        "X / Twitter",
        "YouTube",
        "Email",
        "Phone",
    ]
    ws1.append(headers_1)
    for col_idx in range(1, len(headers_1) + 1):
        cell = ws1.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
    ws1.row_dimensions[1].height = 28
    ws1.freeze_panes = "A2"

    url_cols_1 = {4, 5, 7, 9, 10, 11, 12}
    for row_idx, rec in enumerate(records, start=2):
        row_vals = [
            rec.serial_number,
            rec.agency_name,
            rec.city,
            rec.website,
            rec.agency_linkedin,
            rec.founder_name_role,
            rec.founder_linkedin,
            rec.founder_socials,
            rec.instagram,
            rec.facebook,
            rec.twitter_x,
            rec.youtube,
            rec.email,
            rec.phone,
        ]
        ws1.append(row_vals)
        for col_idx, val in enumerate(row_vals, start=1):
            cell = ws1.cell(row=row_idx, column=col_idx)
            cell.border = thin_border
            if row_idx % 2 == 1:
                cell.fill = alt_fill
            if col_idx in url_cols_1 and isinstance(val, str) and val.startswith("http"):
                cell.hyperlink = val
                cell.font = link_font
            else:
                cell.font = body_font
            cell.alignment = Alignment(
                horizontal="center" if col_idx == 1 else "left",
                vertical="center",
                wrap_text=True,
            )

    widths_1 = [10, 28, 22, 28, 36, 28, 36, 30, 30, 30, 28, 28, 26, 18]
    for idx, w in enumerate(widths_1, start=1):
        ws1.column_dimensions[get_column_letter(idx)].width = w

    # Sheet 2: Summary & GMB Details
    ws2 = wb.create_sheet("Details_Summary")
    headers_2 = [
        "Serial No",
        "Agency Name",
        "City",
        "Search Query",
        "GMB Category",
        "Rating",
        "Reviews",
        "Address",
        "GMB Link",
        "All Social Media Links",
        "Source / Notes",
    ]
    ws2.append(headers_2)
    for col_idx in range(1, len(headers_2) + 1):
        cell = ws2.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
    ws2.row_dimensions[1].height = 28
    ws2.freeze_panes = "A2"

    for row_idx, rec in enumerate(records, start=2):
        row_vals = [
            rec.serial_number,
            rec.agency_name,
            rec.city,
            rec.query,
            rec.gmb_category,
            rec.rating,
            rec.reviews_count,
            rec.address,
            rec.gmb_link,
            rec.all_socials,
            rec.notes,
        ]
        ws2.append(row_vals)
        for col_idx, val in enumerate(row_vals, start=1):
            cell = ws2.cell(row=row_idx, column=col_idx)
            cell.border = thin_border
            if row_idx % 2 == 1:
                cell.fill = alt_fill
            if col_idx == 9 and isinstance(val, str) and val.startswith("http"):
                cell.hyperlink = val
                cell.font = link_font
            else:
                cell.font = body_font
            cell.alignment = Alignment(
                horizontal="center" if col_idx in (1, 6, 7) else "left",
                vertical="center",
                wrap_text=True,
            )

    widths_2 = [10, 28, 22, 24, 24, 10, 10, 36, 36, 48, 24]
    for idx, w in enumerate(widths_2, start=1):
        ws2.column_dimensions[get_column_letter(idx)].width = w

    wb.save(output_path)


def export_to_csv(records: List[AgencySocialRecord], csv_path: str) -> None:
    """Save flat CSV backup alongside Excel."""
    fieldnames = [
        "serial_number",
        "agency_name",
        "city",
        "website",
        "agency_linkedin",
        "founder_name_role",
        "founder_linkedin",
        "founder_socials",
        "instagram",
        "facebook",
        "twitter_x",
        "youtube",
        "email",
        "phone",
        "gmb_link",
        "rating",
        "reviews_count",
        "address",
        "notes",
    ]
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for rec in records:
            writer.writerow({k: getattr(rec, k) for k in fieldnames})


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Extract Indian marketing agencies' LinkedIn, Founder/CEO LinkedIn, and social media profiles."
    )
    parser.add_argument(
        "--cities",
        nargs="+",
        default=INDIA_CITIES,
        help="List of Indian cities to search (default: 12 major Indian hubs).",
    )
    parser.add_argument(
        "--queries",
        nargs="+",
        default=DEFAULT_QUERIES,
        help="Search queries to run per city.",
    )
    parser.add_argument(
        "--per-city",
        type=int,
        default=15,
        help="Max agencies per city (default: 15).",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=100,
        help="Max total agencies to collect (default: 100).",
    )
    parser.add_argument(
        "--output",
        default="indian_marketing_agencies_linkedin.xlsx",
        help="Output Excel file path.",
    )
    parser.add_argument(
        "--csv",
        default="indian_marketing_agencies_linkedin.csv",
        help="Output CSV file path.",
    )
    parser.add_argument(
        "--search-founders",
        action="store_true",
        help="Use DuckDuckGo search fallback when Founder/Agency LinkedIn is not linked on the website.",
    )
    parser.add_argument(
        "--headless",
        action="store_true",
        help="Run Chrome in headless mode.",
    )
    args = parser.parse_args()

    print(
        f"Starting Indian Marketing Agencies LinkedIn Extractor "
        f"(cities={len(args.cities)}, limit={args.limit}, search_fallback={args.search_founders})"
    )
    records = scrape_indian_agencies(
        cities=args.cities,
        queries=args.queries,
        per_city_limit=args.per_city,
        total_limit=args.limit,
        headless=args.headless,
        use_search_fallback=args.search_founders,
    )

    if not records:
        print("No records collected.")
        return

    export_to_excel(records, args.output)
    export_to_csv(records, args.csv)
    print(f"\nDone! Saved {len(records)} agencies to:\n  - {args.output}\n  - {args.csv}")


if __name__ == "__main__":
    main()
