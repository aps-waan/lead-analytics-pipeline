"""
International GMB Extractor for Canada, US, UK, and Australia leads & GMB profiles.
Reuses scraping, auditing, and export utilities from master_gmb_extractor.py.
"""

import argparse
import json
import os
import re
from typing import Dict, List, Tuple

import pandas as pd
import requests


def _load_dotenv(path: str = ".env") -> None:
    if not os.path.exists(path):
        return
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                k, v = line.split("=", 1)
                os.environ.setdefault(k.strip(), v.strip())


_load_dotenv()

from master_gmb_extractor import (
    DEFAULT_NICHES,
    GMBRecord,
    create_driver,
    export_to_excel,
    export_to_html,
    scrape_city,
    upload_to_google_sheets,
    upload_via_gas,
)

COUNTRY_CITIES: Dict[str, List[str]] = {
    "CA": [
        "Toronto, Canada",
        "Vancouver, Canada",
        "Montreal, Canada",
        "Calgary, Canada",
        "Ottawa, Canada",
    ],
    "US": [
        "New York, USA",
        "Los Angeles, USA",
        "Chicago, USA",
        "Houston, USA",
        "Miami, USA",
        "Austin, USA",
    ],
    "UK": [
        "London, UK",
        "Manchester, UK",
        "Birmingham, UK",
        "Leeds, UK",
        "Bristol, UK",
    ],
    "AU": [
        "Sydney, Australia",
        "Melbourne, Australia",
        "Brisbane, Australia",
        "Perth, Australia",
        "Adelaide, Australia",
    ],
}

DEFAULT_COUNTRIES = ["CA", "US", "UK", "AU"]
DEFAULT_GAS_URL = os.environ.get(
    "GAS_URL", "https://script.google.com/macros/s/YOUR_SCRIPT_ID/exec"
)


def fetch_instagram_followers(ig_url: str) -> str:
    """Best-effort fetch of Instagram follower & post counts from public meta tags."""
    try:
        resp = requests.get(
            ig_url,
            headers={
                "User-Agent": (
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) "
                    "Chrome/124.0.0.0 Safari/537.36"
                )
            },
            timeout=6,
        )
        if resp.status_code != 200:
            return ""
        followers_match = re.search(r"([\d.,]+[KMB]?)\s+Followers", resp.text, re.IGNORECASE)
        posts_match = re.search(r"([\d.,]+[KMB]?)\s+Posts", resp.text, re.IGNORECASE)
        parts = []
        if followers_match:
            parts.append(f"{followers_match.group(1)} followers")
        if posts_match:
            parts.append(f"{posts_match.group(1)} posts")
        return ", ".join(parts)
    except Exception:
        pass
    return ""


def enrich_instagram_followers(records: List[GMBRecord]) -> None:
    """Append Instagram follower & post counts to social_media for any record with an IG link."""
    for rec in records:
        if not rec.social_media or "instagram.com" not in rec.social_media.lower():
            continue
        ig_match = re.search(r"https?://(?:www\.)?instagram\.com/[^\s,|]+", rec.social_media, re.IGNORECASE)
        if not ig_match:
            continue
        ig_url = ig_match.group(0).rstrip("/")
        stats = fetch_instagram_followers(ig_url)
        if stats:
            rec.social_media = rec.social_media.replace(
                ig_match.group(0), f"{ig_match.group(0)} ({stats})"
            )


def build_rankspiders_problem_statement(rec: GMBRecord) -> str:
    """Generate a tailored RankSpiders agency problem statement based on the lead's gaps."""
    problems = []
    status = (rec.website_status or "").lower()
    if not rec.website or "no website" in status or "broken" in status or "unreachable" in status:
        problems.append("No working website — losing high-intent search traffic; RankSpiders can build a high-converting site + local SEO.")
    elif "outdated" in status or "slow" in status or "not mobile" in status or "http" in status:
        problems.append("Website UX/SEO issues — RankSpiders can redesign & optimize for mobile speed and conversions.")

    if rec.reviews_count < 30:
        problems.append(f"Low review volume ({rec.reviews_count} reviews) — RankSpiders can automate review generation & local pack ranking.")

    if (rec.has_posts or "").lower() in ("no", ""):
        problems.append("Inactive GMB Posts — RankSpiders can manage weekly GMB updates to boost map visibility.")

    if not rec.social_media:
        problems.append("No social media links found — RankSpiders can build & grow their social presence.")

    if not problems:
        problems.append("Ranking outside top local pack — RankSpiders can scale local SEO, paid ads, and conversion rate optimization.")

    return " ".join(problems)


def generate_groq_problem_and_charge(rec: GMBRecord, api_key: str) -> Tuple[str, str]:
    """Use Groq LLM API to generate a tailored RankSpiders problem statement and pricing estimate."""
    prompt = (
        f"Business: {rec.name} ({rec.industry} in {rec.city})\n"
        f"Rating: {rec.rating} ({rec.reviews_count} reviews)\n"
        f"Website: {rec.website or 'None'} | Status: {rec.website_status}\n"
        f"Audit: {rec.website_audit_notes}\n"
        f"GMB Posts: {rec.has_posts} | Social: {rec.social_media or 'None'}\n\n"
        "Return ONLY valid JSON with two keys:\n"
        '1. "problem_statement": 1-2 concise sentences on the specific growth/marketing problem this business has and how RankSpiders solves it.\n'
        '2. "estimated_charge": realistic agency pricing in USD for this market (e.g. "$1,500 setup + $800/mo").'
    )
    try:
        resp = requests.post(
            "https://api.groq.com/openai/v1/chat/completions",
            headers={
                "Authorization": f"Bearer {api_key}",
                "Content-Type": "application/json",
            },
            json={
                "model": "llama-3.1-8b-instant",
                "messages": [{"role": "user", "content": prompt}],
                "temperature": 0.4,
                "max_tokens": 160,
                "response_format": {"type": "json_object"},
            },
            timeout=10,
        )
        if resp.status_code == 200:
            data = json.loads(resp.json()["choices"][0]["message"]["content"])
            ps = str(data.get("problem_statement", "")).strip()
            charge = str(data.get("estimated_charge", "")).strip()
            if ps and charge:
                return ps, charge
    except Exception:
        pass
    return "", ""


def enrich_rankspiders_angles(
    records: List[GMBRecord], groq_api_key: str = ""
) -> Dict[int, Tuple[str, str]]:
    """Return {id(rec): (problem_statement, estimated_charge)} for each lead."""
    extras: Dict[int, Tuple[str, str]] = {}
    for rec in records:
        ps, charge = (
            generate_groq_problem_and_charge(rec, groq_api_key)
            if groq_api_key
            else ("", "")
        )
        if not ps:
            ps = build_rankspiders_problem_statement(rec)
        if not charge:
            charge = "$1,200 - $2,500/mo"
        extras[id(rec)] = (ps, charge)
    return extras


def export_intl_excel(
    records: List[GMBRecord],
    extras: Dict[int, Tuple[str, str]],
    output_path: str,
) -> None:
    """Export international leads to Excel including Problem Statement and Estimated Charge."""
    rows = []
    for rec in records:
        ps, charge = extras.get(id(rec), ("", ""))
        rows.append(
            {
                "Industry": rec.industry,
                "City": rec.city,
                "Rank": rec.rank,
                "Business Name": rec.name,
                "GMB Link": rec.gmb_link,
                "Phone": rec.phone,
                "Email": rec.email,
                "Address": rec.address,
                "Website": rec.website,
                "Social Media": rec.social_media,
                "Rating": rec.rating,
                "Reviews": rec.reviews_count,
                "Website Status": rec.website_status,
                "Website Audit Notes": rec.website_audit_notes,
                "Has Posts": rec.has_posts,
                "Has Services": rec.has_services,
                "Problem Statement We Can Solve": ps,
                "How Much We Can Charge": charge,
            }
        )
    pd.DataFrame(rows).to_excel(output_path, index=False)
    print(f"[✓] Saved {len(rows)} international leads to {output_path}")


def upload_intl_via_gas(
    records: List[GMBRecord],
    extras: Dict[int, Tuple[str, str]],
    gas_url: str,
    clear_all: bool = True,
) -> None:
    """POST international leads (with Problem Statement & Charge columns) to Google Apps Script."""
    headers = [
        "Industry",
        "City",
        "Rank",
        "Business Name",
        "GMB Link",
        "Phone",
        "Email",
        "Address",
        "Website",
        "Social Media",
        "Rating",
        "Reviews",
        "Website Status",
        "Website Audit Notes",
        "Problem Statement We Can Solve",
        "How Much We Can Charge",
    ]
    rows = []
    for rec in records:
        ps, charge = extras.get(id(rec), ("", ""))
        rows.append(
            [
                rec.industry,
                rec.city,
                rec.rank,
                rec.name,
                rec.gmb_link,
                rec.phone,
                rec.email,
                rec.address,
                rec.website,
                rec.social_media,
                rec.rating,
                rec.reviews_count,
                rec.website_status,
                rec.website_audit_notes,
                ps,
                charge,
            ]
        )
    payload = {
        "clear_all": clear_all,
        "clear_sheet": clear_all,
        "gmb_leads_headers": headers,
        "gmb_leads_rows": rows,
    }
    resp = requests.post(gas_url, json=payload, timeout=60)
    print(f"[✓] GAS upload status {resp.status_code}: {resp.text[:200]}")


def resolve_cities(countries: List[str], custom_cities: List[str]) -> List[str]:
    """Return custom cities if provided, otherwise expand selected country codes."""
    if custom_cities:
        return custom_cities
    cities: List[str] = []
    for code in countries:
        key = code.upper()
        if key not in COUNTRY_CITIES:
            raise ValueError(f"Unsupported country code '{code}'. Choose from: {', '.join(COUNTRY_CITIES)}")
        cities.extend(COUNTRY_CITIES[key])
    return cities


def main():
    parser = argparse.ArgumentParser(
        description="International GMB Extractor for Canada, US, UK, and Australia leads."
    )
    parser.add_argument(
        "--countries",
        nargs="+",
        default=DEFAULT_COUNTRIES,
        help="Country codes to target: CA, US, UK, AU (default: all four)",
    )
    parser.add_argument(
        "--cities",
        nargs="+",
        default=[],
        help="Optional custom list of cities (overrides --countries)",
    )
    parser.add_argument(
        "--query",
        default="",
        help="Single search query (if omitted, uses --niches)",
    )
    parser.add_argument(
        "--niches",
        nargs="+",
        default=DEFAULT_NICHES,
        help="List of industries/niches to scrape",
    )
    parser.add_argument(
        "--target-per-country",
        type=int,
        default=100,
        help="Stop once this many leads are collected per country (default: 100)",
    )
    parser.add_argument(
        "--per-niche",
        type=int,
        default=0,
        help="Max leads per niche per country (default: auto-split target-per-country evenly across niches)",
    )
    parser.add_argument(
        "--skip-first",
        type=int,
        default=20,
        help="Top results to skip per city (default: 20)",
    )
    parser.add_argument(
        "--max-results",
        type=int,
        default=20,
        help="Listings to inspect per city after skipping (default: 20)",
    )
    parser.add_argument(
        "--min-reviews",
        type=int,
        default=0,
        help="Minimum review count allowed (default: 0)",
    )
    parser.add_argument(
        "--max-reviews",
        type=int,
        default=250,
        help="Maximum review count allowed (default: 250)",
    )
    parser.add_argument(
        "--max-rating",
        type=float,
        default=5.1,
        help="Maximum rating allowed, exclusive (default: 5.1)",
    )
    parser.add_argument(
        "--output",
        default="intl_leads.xlsx",
        help="Output Excel file (default: intl_leads.xlsx)",
    )
    parser.add_argument(
        "--html-output",
        default="intl_leads_dashboard.html",
        help="Output HTML dashboard file (default: intl_leads_dashboard.html)",
    )
    parser.add_argument(
        "--screenshots-dir",
        default="screenshots/intl",
        help="Root directory for website screenshots (default: screenshots/intl)",
    )
    parser.add_argument(
        "--headless",
        action="store_true",
        help="Run Chrome in headless mode",
    )
    parser.add_argument(
        "--no-clear-sheet",
        action="store_true",
        help="Do not clear existing Google Sheet data before uploading (default: clears sheet)",
    )
    parser.add_argument(
        "--gsheet-id",
        default="",
        help="Google Sheet ID or URL to auto-upload/update after the run",
    )
    parser.add_argument(
        "--gsheet-creds",
        default="service_account.json",
        help="Path to Google Service Account JSON key (default: service_account.json)",
    )
    parser.add_argument(
        "--gas-url",
        default=DEFAULT_GAS_URL,
        help="Google Apps Script Web App URL to POST data to after the run",
    )
    parser.add_argument(
        "--groq-api-key",
        default=os.environ.get("GROQ_API_KEY", ""),
        help="Groq API key for AI-generated RankSpiders problem statements (or set GROQ_API_KEY)",
    )

    args = parser.parse_args()
    queries = [args.query] if args.query else args.niches
    country_groups = (
        [("CUSTOM", args.cities)]
        if args.cities
        else [(c.upper(), resolve_cities([c], [])) for c in args.countries]
    )

    driver = create_driver(headless=args.headless)
    all_records: List[GMBRecord] = []

    try:
        per_niche_cap = (
            args.per_niche
            if args.per_niche > 0
            else max(1, args.target_per_country // len(queries))
        )
        for country_code, cities in country_groups:
            country_records: List[GMBRecord] = []
            print(
                f"\n================ COUNTRY: {country_code} "
                f"(target: {args.target_per_country}, max/niche: {per_niche_cap}) ================"
            )
            for niche in queries:
                if len(country_records) >= args.target_per_country:
                    break
                niche_records: List[GMBRecord] = []
                for city in cities:
                    if len(niche_records) >= per_niche_cap or len(country_records) + len(niche_records) >= args.target_per_country:
                        break
                    try:
                        city_records = scrape_city(
                            driver=driver,
                            query=niche,
                            city=city,
                            skip_first=args.skip_first,
                            max_results=args.max_results,
                            min_reviews=args.min_reviews,
                            max_reviews=args.max_reviews,
                            max_rating=args.max_rating,
                            screenshots_root=args.screenshots_dir,
                        )
                        niche_records.extend(city_records)
                    except Exception as e:
                        print(f"[!] Error scraping {niche} in {city}: {e}")

                country_records.extend(niche_records[:per_niche_cap])
                print(
                    f"[*] {country_code} | {niche}: +{min(len(niche_records), per_niche_cap)} "
                    f"(total: {len(country_records)}/{args.target_per_country})"
                )

            all_records.extend(country_records[: args.target_per_country])
    finally:
        driver.quit()

    enrich_instagram_followers(all_records)
    extras = enrich_rankspiders_angles(all_records, groq_api_key=args.groq_api_key)
    export_intl_excel(all_records, extras, args.output)
    export_to_html(all_records, args.html_output)

    if args.gsheet_id:
        upload_to_google_sheets(all_records, args.gsheet_id, args.gsheet_creds)
    if args.gas_url and "YOUR_SCRIPT_ID" not in args.gas_url:
        upload_intl_via_gas(all_records, extras, args.gas_url, clear_all=not args.no_clear_sheet)


if __name__ == "__main__":
    main()
