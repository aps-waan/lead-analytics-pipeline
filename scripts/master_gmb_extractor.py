"""
Master GMB Data Extractor & Website Auditor
-------------------------------------------
Standalone Python Selenium script that:
1. Searches Google Maps for a query across one or more cities.
2. Skips the top N results (default: 20) to target 2nd/3rd page rankings.
3. Filters out businesses with more than --max-reviews (default: 40).
4. Extracts GMB Link, Name, Address, Phone, Website, Rating, Reviews Count.
5. Checks GMB profile for Posts/Updates, Services, and Products.
6. Opens each website, takes a screenshot, and classifies it as Modern vs Old/Outdated.
7. Exports everything to an Excel (.xlsx) file with two separate sheets:
   - GMB_Leads
   - Posts_Services_Products
"""

import argparse
import base64
import html
import io
import json
import os
import re
import time
from dataclasses import dataclass
from datetime import datetime
from typing import List, Tuple
from urllib.parse import quote_plus
from urllib.request import Request, urlopen

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from selenium import webdriver
from selenium.common.exceptions import (
    NoSuchElementException,
    TimeoutException,
    WebDriverException,
)
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

DEFAULT_CITIES = [
    "Bengaluru",
    "Mumbai",
    "Gurugram",
    "Chandigarh",
    "Mohali",
    "Pune",
    "Hyderabad",
]

DEFAULT_NICHES = [
    "Doctors",
    "Dental clinic",
    "Aluminium doors and windows",
    "Immigration",
    "Restaurants",
    "wordpress",
    "startups",
    "construction companies",
    "cleaning company",
    "travel agency",
]


@dataclass
class GMBRecord:
    industry: str
    city: str
    rank: int
    name: str
    gmb_link: str
    phone: str
    email: str
    address: str
    website: str
    social_media: str
    rating: str
    reviews_count: int
    website_status: str
    website_audit_notes: str
    screenshot_path: str
    has_posts: str
    posts_info: str
    has_services: str
    services_info: str
    has_products: str
    products_info: str


def sanitize_filename(name: str) -> str:
    """Sanitize business name for safe filesystem paths."""
    cleaned = re.sub(r'[\\/*?:"<>|]', "", name).strip()
    cleaned = re.sub(r"\s+", "_", cleaned)
    return cleaned[:60] or "business"


def create_driver(headless: bool = False) -> webdriver.Chrome:
    """Initialize Chrome WebDriver with sensible defaults."""
    options = Options()
    if headless:
        options.add_argument("--headless=new")
    options.add_argument("--start-maximized")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--lang=en-US")
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option("useAutomationExtension", False)
    driver = webdriver.Chrome(options=options)
    driver.set_page_load_timeout(45)
    return driver


def parse_reviews_count(text: str) -> int:
    """Extract integer review count from text like '(34)' or '34 reviews'."""
    if not text:
        return 0
    match = re.search(r"([\d,]+)", text)
    if match:
        return int(match.group(1).replace(",", ""))
    return 0


def parse_rating(text: str) -> float:
    """Extract float rating from text like '3.8' or '4.2'."""
    if not text:
        return 0.0
    match = re.search(r"(\d+(?:\.\d+)?)", text)
    if match:
        return float(match.group(1))
    return 0.0


def safe_text(driver: webdriver.Chrome, by: By, selector: str) -> str:
    """Return stripped text of first matching element, or empty string."""
    try:
        el = driver.find_element(by, selector)
        return el.text.strip()
    except NoSuchElementException:
        return ""


def scroll_results_feed(driver: webdriver.Chrome, target_count: int) -> List[str]:
    """Scroll Google Maps results panel until `target_count` URLs are collected."""
    wait = WebDriverWait(driver, 15)
    feed = wait.until(
        EC.presence_of_element_located((By.CSS_SELECTOR, 'div[role="feed"]'))
    )

    last_height = 0
    same_height_rounds = 0
    urls: List[str] = []

    while True:
        links = driver.find_elements(By.CSS_SELECTOR, "a.hfpxzc")
        urls = []
        seen = set()
        for link in links:
            href = link.get_attribute("href")
            if href and "/maps/place/" in href and href not in seen:
                seen.add(href)
                urls.append(href)

        if len(urls) >= target_count:
            break

        end_markers = driver.find_elements(
            By.XPATH, "//*[contains(text(), \"reached the end of the list\")]"
        )
        if end_markers:
            break

        driver.execute_script(
            "arguments[0].scrollTop = arguments[0].scrollHeight;", feed
        )
        time.sleep(2.5)

        new_height = driver.execute_script("return arguments[0].scrollHeight;", feed)
        if new_height == last_height:
            same_height_rounds += 1
            if same_height_rounds >= 6:
                break
        else:
            same_height_rounds = 0
        last_height = new_height

    return urls


def check_posts_services_products(
    driver: webdriver.Chrome,
) -> Tuple[str, str, str, str, str, str]:
    """Inspect the GMB profile page for Posts/Updates, Services, and Products."""
    page_text = driver.find_element(By.TAG_NAME, "body").text

    # Posts / Updates
    has_posts = "No"
    posts_info = "None detected"
    post_indicators = driver.find_elements(
        By.XPATH,
        "//button[contains(@aria-label, 'Updates') or contains(., 'Updates')] | "
        "//*[contains(text(), 'Updates from') or contains(text(), 'From the owner')]",
    )
    if post_indicators:
        has_posts = "Yes"
        posts_info = "Updates/Posts section present"

    # Services
    has_services = "No"
    services_info = "None detected"
    service_tabs = driver.find_elements(
        By.XPATH,
        "//button[@role='tab' and (contains(., 'Services') or contains(@aria-label, 'Services'))]",
    )
    if service_tabs:
        has_services = "Yes"
        try:
            service_tabs[0].click()
            time.sleep(1.2)
            svc_text = driver.find_element(By.TAG_NAME, "body").text
            lines = [ln.strip() for ln in svc_text.splitlines() if ln.strip()]
            services_info = " | ".join(lines[:8])[:250]
        except Exception:
            services_info = "Services tab present"
    elif "Services" in page_text:
        has_services = "Yes"
        services_info = "Services mentioned on profile"

    # Products
    has_products = "No"
    products_info = "None detected"
    product_tabs = driver.find_elements(
        By.XPATH,
        "//button[@role='tab' and (contains(., 'Products') or contains(@aria-label, 'Products'))] | "
        "//*[contains(text(), 'Products') and (self::h2 or self::h3 or self::div)]",
    )
    if product_tabs:
        has_products = "Yes"
        products_info = "Products section/tab present"

    return (
        has_posts,
        posts_info,
        has_services,
        services_info,
        has_products,
        products_info,
    )


def extract_email_from_html(page_html: str) -> str:
    """Extract the most likely business contact email from website HTML."""
    if not page_html:
        return ""
    mailto_matches = re.findall(r"mailto:([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})", page_html, re.I)
    text_matches = re.findall(r"\b[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}\b", page_html)
    candidates = mailto_matches + text_matches
    ignore_domains = ("example.com", "sentry.io", "wixpress.com", "schema.org", "w3.org", "googleapis.com")
    ignore_exts = (".png", ".jpg", ".jpeg", ".gif", ".svg", ".webp", ".css", ".js")
    for em in candidates:
        low = em.lower()
        if any(low.endswith(ext) for ext in ignore_exts):
            continue
        if any(dom in low for dom in ignore_domains):
            continue
        return em
    return ""


def extract_social_links_from_html(page_html: str) -> str:
    """Extract unique social media profile URLs from website HTML."""
    if not page_html:
        return ""
    patterns = [
        r"https?://(?:www\.)?instagram\.com/[a-zA-Z0-9_.-]+/?",
        r"https?://(?:www\.)?facebook\.com/[a-zA-Z0-9_.-]+/?",
        r"https?://(?:www\.)?linkedin\.com/(?:company|in)/[a-zA-Z0-9_.-]+/?",
        r"https?://(?:www\.)?youtube\.com/(?:@|channel/|c/)[a-zA-Z0-9_.-]+/?",
        r"https?://(?:www\.)?(?:twitter\.com|x\.com)/[a-zA-Z0-9_.-]+/?",
    ]
    found = []
    seen = set()
    for pat in patterns:
        for match in re.findall(pat, page_html, re.I):
            clean = match.rstrip("/")
            low = clean.lower()
            if low not in seen and not any(x in low for x in ("sharer", "intent/", "share.php")):
                seen.add(low)
                found.append(clean)
                break
    return " | ".join(found)


def audit_website(
    driver: webdriver.Chrome, url: str, screenshot_dir: str, business_name: str
) -> Tuple[str, str, str, str, str]:
    """Open business website, take screenshot, extract email & social links, and classify Modern vs Old."""
    if not url:
        return ("No Website", "No website listed on GMB", "", "", "")

    if not url.startswith(("http://", "https://")):
        url = "https://" + url

    os.makedirs(screenshot_dir, exist_ok=True)
    filename = f"{sanitize_filename(business_name)}.png"
    screenshot_path = os.path.join(screenshot_dir, filename)

    try:
        driver.get(url)
        time.sleep(3)
    except (TimeoutException, WebDriverException) as e:
        return ("Unreachable", f"Failed to load: {type(e).__name__}", "", "", "")

    try:
        total_height = driver.execute_script(
            "return Math.max(document.body.scrollHeight, document.documentElement.scrollHeight);"
        )
        base_name = sanitize_filename(business_name)
        saved_paths = []
        for i, ratio in enumerate((0.0, 0.45, 0.9), start=1):
            y = int(max(0, (total_height - 800) * ratio))
            driver.execute_script(f"window.scrollTo(0, {y});")
            time.sleep(0.8)
            shot_path = os.path.join(screenshot_dir, f"{base_name}_{i}.png")
            driver.save_screenshot(shot_path)
            saved_paths.append(shot_path)
        screenshot_path = saved_paths[0] if saved_paths else ""
    except Exception:
        screenshot_path = ""

    notes = []
    score = 0
    current_url = driver.current_url.lower()
    html = driver.page_source.lower()

    if current_url.startswith("https://"):
        score += 1
        notes.append("HTTPS")
    else:
        score -= 2
        notes.append("No HTTPS (HTTP only)")

    if 'name="viewport"' in html or "name='viewport'" in html:
        score += 2
        notes.append("Mobile viewport")
    else:
        score -= 2
        notes.append("Missing viewport (not mobile-friendly)")

    modern_signals = [
        "tailwindcss",
        "bootstrap",
        "elementor",
        "webflow",
        "shopify",
        "wixstatic",
        "squarespace",
        "__next",
        "react",
        "display:flex",
        "display:grid",
    ]
    found_modern = [sig for sig in modern_signals if sig in html]
    if found_modern:
        score += 2
        notes.append(f"Modern stack ({', '.join(found_modern[:3])})")

    old_signals = ["<font ", "<center>", "<marquee", "frameset", "shockwave-flash"]
    found_old = [sig for sig in old_signals if sig in html]
    if found_old:
        score -= 3
        notes.append(f"Legacy tags ({', '.join(found_old)})")

    years = re.findall(r"(?:©|copyright|\(c\))\s*(20\d{2})", html)
    if years:
        latest_year = max(int(y) for y in years)
        if latest_year >= datetime.now().year - 2:
            score += 1
            notes.append(f"Recent copyright ({latest_year})")
        else:
            score -= 1
            notes.append(f"Old copyright ({latest_year})")

    if score >= 3:
        status = "Modern"
    elif score >= 1:
        status = "Moderate"
    else:
        status = "Old / Outdated"

    email = extract_email_from_html(driver.page_source)
    social_media = extract_social_links_from_html(driver.page_source)
    return (status, "; ".join(notes), screenshot_path, email, social_media)


def scrape_city(
    driver: webdriver.Chrome,
    query: str,
    city: str,
    skip_first: int,
    max_results: int,
    min_reviews: int,
    max_reviews: int,
    max_rating: float,
    screenshots_root: str,
) -> List[GMBRecord]:
    """Scrape 2nd/3rd page GMB listings for a single city."""
    search_term = f"{query} in {city}" if city else query
    records: List[GMBRecord] = []

    print(f"\n================ {city.upper()} ================")
    print(f"[*] Searching Google Maps for: {search_term}")
    search_url = f"https://www.google.com/maps/search/{quote_plus(search_term)}"
    try:
        driver.get(search_url)
    except TimeoutException:
        driver.execute_script("window.stop();")
    time.sleep(4)

    # Dismiss Google consent popup if present
    try:
        consent_btns = driver.find_elements(
            By.XPATH,
            "//button[contains(., 'Accept all') or contains(., 'Reject all') or contains(., 'I agree')]",
        )
        if consent_btns:
            consent_btns[0].click()
            time.sleep(2)
    except Exception:
        pass

    target_total = skip_first + max_results
    print(
        f"[*] Scrolling to collect up to {target_total} listings "
        f"(skipping first {skip_first} to target 2nd/3rd page)..."
    )
    all_urls = scroll_results_feed(driver, target_total)
    print(f"[*] Collected {len(all_urls)} total listings.")

    target_urls = all_urls[skip_first : skip_first + max_results]
    if not target_urls:
        print(f"[!] No listings found for {city} after skipping {skip_first}.")
        return records

    city_screenshot_dir = os.path.join(screenshots_root, sanitize_filename(city.lower()))

    for idx, gmb_url in enumerate(target_urls, start=skip_first + 1):
        print(f"[{city} #{idx}] Opening: {gmb_url}")
        try:
            driver.get(gmb_url)
            time.sleep(3)
        except Exception as e:
            print(f"  [!] Failed to load GMB page: {e}")
            continue

        name = safe_text(driver, By.CSS_SELECTOR, "h1.DUwDvf") or safe_text(
            driver, By.TAG_NAME, "h1"
        )
        rating = safe_text(driver, By.CSS_SELECTOR, "div.F7nice span[aria-hidden='true']")
        rating_val = parse_rating(rating)
        reviews_raw = safe_text(
            driver, By.CSS_SELECTOR, "div.F7nice span[aria-label*='review']"
        ) or safe_text(driver, By.CSS_SELECTOR, "div.F7nice")
        reviews_count = parse_reviews_count(reviews_raw)

        if not (min_reviews <= reviews_count <= max_reviews):
            print(
                f"  [-] Skipping '{name}' (reviews {reviews_count} not in {min_reviews}-{max_reviews})"
            )
            continue

        if max_rating <= 5.0 and (rating_val <= 0.0 or rating_val >= max_rating):
            print(
                f"  [-] Skipping '{name}' (rating {rating_val} not under {max_rating})"
            )
            continue

        address = safe_text(
            driver, By.CSS_SELECTOR, "button[data-item-id='address'] div.Io6YTe"
        )
        phone = safe_text(
            driver, By.CSS_SELECTOR, "button[data-item-id^='phone:'] div.Io6YTe"
        )

        website = ""
        try:
            web_el = driver.find_element(By.CSS_SELECTOR, "a[data-item-id='authority']")
            website = web_el.get_attribute("href") or ""
        except NoSuchElementException:
            pass

        (
            has_posts,
            posts_info,
            has_services,
            services_info,
            has_products,
            products_info,
        ) = check_posts_services_products(driver)

        website_status, audit_notes, screenshot_path, email, social_media = audit_website(
            driver, website, city_screenshot_dir, name or f"biz_{idx}"
        )

        print(
            f"  [+] Kept: {name} | Reviews: {reviews_count} | "
            f"Web: {website_status} | Posts: {has_posts} | "
            f"Services: {has_services} | Products: {has_products}"
        )

        records.append(
            GMBRecord(
                industry=query,
                city=city,
                rank=idx,
                name=name,
                gmb_link=gmb_url,
                phone=phone,
                email=email,
                address=address,
                website=website,
                social_media=social_media,
                rating=rating,
                reviews_count=reviews_count,
                website_status=website_status,
                website_audit_notes=audit_notes,
                screenshot_path=screenshot_path,
                has_posts=has_posts,
                posts_info=posts_info,
                has_services=has_services,
                services_info=services_info,
                has_products=has_products,
                products_info=products_info,
            )
        )

    return records


def export_to_excel(records: List[GMBRecord], output_path: str) -> None:
    """Export GMB records to an Excel workbook with two separate sheets."""
    wb = openpyxl.Workbook()

    ws1 = wb.active
    ws1.title = "GMB_Leads"
    ws1.append(
        [
            "Industry",
            "City",
            "Rank",
            "Business Name",
            "GMB Profile Link",
            "Phone",
            "Email",
            "Address",
            "Rating",
            "Reviews Count",
            "Website",
            "Social Media",
            "Website Status",
            "Website Audit Notes",
            "Screenshot Path",
            "Screenshot",
        ]
    )

    ws2 = wb.create_sheet(title="Posts_Services_Products")
    ws2.append(
        [
            "Industry",
            "City",
            "Rank",
            "Business Name",
            "GMB Profile Link",
            "Has Posts",
            "Posts Details",
            "Has Services",
            "Services Details",
            "Has Products",
            "Products Details",
        ]
    )

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    for ws in (ws1, ws2):
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

    for row_idx, rec in enumerate(records, start=2):
        ws1.append(
            [
                rec.industry,
                rec.city,
                rec.rank,
                rec.name,
                rec.gmb_link,
                rec.phone,
                rec.email,
                rec.address,
                rec.rating,
                rec.reviews_count,
                rec.website,
                rec.social_media,
                rec.website_status,
                rec.website_audit_notes,
                rec.screenshot_path,
                "",
            ]
        )
        if rec.screenshot_path and os.path.exists(rec.screenshot_path):
            try:
                img = XLImage(rec.screenshot_path)
                img.width = 220
                img.height = 130
                ws1.add_image(img, f"N{row_idx}")
                ws1.row_dimensions[row_idx].height = 105
            except Exception:
                pass
        ws2.append(
            [
                rec.industry,
                rec.city,
                rec.rank,
                rec.name,
                rec.gmb_link,
                rec.has_posts,
                rec.posts_info,
                rec.has_services,
                rec.services_info,
                rec.has_products,
                rec.products_info,
            ]
        )

    for ws in (ws1, ws2):
        for col in ws.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            col_letter = get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = min(max_len + 4, 55)

    ws1.column_dimensions["N"].width = 32
    wb.save(output_path)
    print(f"\n[✓] Saved {len(records)} leads to {output_path}")


def upload_to_google_sheets(
    records: List[GMBRecord], sheet_id_or_url: str, creds_path: str
) -> None:
    """Upload/update both sheets in a Google Spreadsheet using a Service Account."""
    import gspread  # type: ignore[import-not-found]
    from google.oauth2.service_account import Credentials  # type: ignore[import-not-found]

    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_file(creds_path, scopes=scopes)
    client = gspread.authorize(creds)

    if sheet_id_or_url.startswith("http"):
        sh = client.open_by_url(sheet_id_or_url)
    else:
        sh = client.open_by_key(sheet_id_or_url)

    def upsert_tab(title: str, headers: List[str], rows: List[List[object]]):
        try:
            ws = sh.worksheet(title)
            ws.clear()
        except gspread.WorksheetNotFound:
            ws = sh.add_worksheet(title=title, rows=max(len(rows) + 10, 100), cols=len(headers))
        ws.update(values=[headers] + rows, range_name="A1")

    headers_1 = [
        "City",
        "Rank",
        "Business Name",
        "GMB Profile Link",
        "Phone",
        "Address",
        "Rating",
        "Reviews Count",
        "Website",
        "Website Status",
        "Website Audit Notes",
        "Screenshot Path",
    ]
    rows_1 = [
        [
            r.city,
            r.rank,
            r.name,
            r.gmb_link,
            r.phone,
            r.address,
            r.rating,
            r.reviews_count,
            r.website,
            r.website_status,
            r.website_audit_notes,
            r.screenshot_path,
        ]
        for r in records
    ]
    upsert_tab("GMB_Leads", headers_1, rows_1)

    headers_2 = [
        "City",
        "Rank",
        "Business Name",
        "GMB Profile Link",
        "Has Posts",
        "Posts Details",
        "Has Services",
        "Services Details",
        "Has Products",
        "Products Details",
    ]
    rows_2 = [
        [
            r.city,
            r.rank,
            r.name,
            r.gmb_link,
            r.has_posts,
            r.posts_info,
            r.has_services,
            r.services_info,
            r.has_products,
            r.products_info,
        ]
        for r in records
    ]
    upsert_tab("Posts_Services_Products", headers_2, rows_2)
    print(f"[✓] Updated Google Sheet: {sh.url}")


def _post_json(url: str, payload: dict) -> str:
    """POST JSON to a URL and return response text."""
    req = Request(
        url,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urlopen(req, timeout=60) as resp:
        return resp.read().decode("utf-8")


def upload_via_gas(records: List[GMBRecord], gas_url: str, clear_all: bool = False) -> None:
    """Send extracted records first, then resized screenshots 1-by-1 to GAS."""
    sheet_payload = {
        "clear_all": clear_all,
        "send_email": True,
        "gmb_leads_headers": [
            "Industry",
            "City",
            "Rank",
            "Business Name",
            "GMB Profile Link",
            "Phone",
            "Email",
            "Address",
            "Rating",
            "Reviews Count",
            "Website",
            "Social Media",
            "Website Status",
            "Website Audit Notes",
            "Screenshot Path",
        ],
        "gmb_leads_rows": [
            [
                r.industry,
                r.city,
                r.rank,
                r.name,
                r.gmb_link,
                r.phone,
                r.email,
                r.address,
                r.rating,
                r.reviews_count,
                r.website,
                r.social_media,
                r.website_status,
                r.website_audit_notes,
                r.screenshot_path,
            ]
            for r in records
        ],
        "psp_headers": [
            "Industry",
            "City",
            "Rank",
            "Business Name",
            "GMB Profile Link",
            "Has Posts",
            "Posts Details",
            "Has Services",
            "Services Details",
            "Has Products",
            "Products Details",
        ],
        "psp_rows": [
            [
                r.industry,
                r.city,
                r.rank,
                r.name,
                r.gmb_link,
                r.has_posts,
                r.posts_info,
                r.has_services,
                r.services_info,
                r.has_products,
                r.products_info,
            ]
            for r in records
        ],
    }

    try:
        resp_text = _post_json(gas_url, sheet_payload)
        print(f"[✓] GAS Sheet update response: {resp_text}")
    except Exception as e:
        print(f"[!] GAS Sheet upload failed (local Excel is still saved): {e}")
        return

    # Upload screenshots resized to 800px wide, 1 per POST so GAS never times out
    from PIL import Image as PILImage  # type: ignore[import-not-found]

    for r in records:
        if not r.screenshot_path:
            continue
        base_dir = os.path.dirname(r.screenshot_path)
        base_name = sanitize_filename(r.name or "business")
        for i in range(1, 4):
            p = os.path.join(base_dir, f"{base_name}_{i}.png")
            if os.path.exists(p):
                try:
                    im = PILImage.open(p)
                    im.thumbnail((800, 800))
                    buf = io.BytesIO()
                    im.save(buf, format="PNG", optimize=True)
                    item = {
                        "city": r.city,
                        "filename": f"{base_name}_{i}.png",
                        "data_b64": base64.b64encode(buf.getvalue()).decode("ascii"),
                    }
                    resp_text = _post_json(gas_url, {"screenshots": [item]})
                    print(f"[✓] GAS Screenshot {item['filename']}: {resp_text}")
                except Exception as e:
                    print(f"[!] GAS Screenshot {base_name}_{i}.png failed: {e}")


def export_to_html(records: List[GMBRecord], output_path: str = "leads_dashboard.html") -> None:
    """Generate a card-style HTML dashboard with screenshots above and details below."""
    cards_html = []
    for rec in records:
        base_dir = os.path.dirname(rec.screenshot_path) if rec.screenshot_path else ""
        base_name = sanitize_filename(rec.name or "business")
        shots = []
        if base_dir:
            for i in range(1, 4):
                p = os.path.join(base_dir, f"{base_name}_{i}.png")
                if os.path.exists(p):
                    shots.append(p.replace("\\", "/"))

        img_html = (
            f'<img src="{html.escape(shots[0])}" alt="{html.escape(rec.name)}" />'
            if shots
            else '<div class="no-img">No Website Screenshot</div>'
        )
        status_cls = "modern" if "Modern" in rec.website_status else ("old" if "Old" in rec.website_status else "mod")
        gmb_btn = f'<a class="btn primary" href="{html.escape(rec.gmb_link)}" target="_blank">GMB Profile</a>' if rec.gmb_link else ""
        web_btn = f'<a class="btn" href="{html.escape(rec.website)}" target="_blank">Visit Site</a>' if rec.website else ""

        cards_html.append(f"""
        <div class="card">
          <div class="card-top">
            <span class="pill">{html.escape(rec.city.upper())} · #{rec.rank}</span>
            <span class="pill {status_cls}">{html.escape(rec.website_status)}</span>
          </div>
          <h2>{html.escape(rec.name or 'Unnamed Business')}</h2>
          <p class="sub">{html.escape(rec.address or 'No address listed')}</p>
          <div class="shot">{img_html}</div>
          <div class="tags">
            <span class="tag">★ {html.escape(rec.rating or 'N/A')}</span>
            <span class="tag">{rec.reviews_count} Reviews</span>
            <span class="tag">Posts: {html.escape(rec.has_posts)}</span>
            <span class="tag">Services: {html.escape(rec.has_services)}</span>
            <span class="tag">Products: {html.escape(rec.has_products)}</span>
          </div>
          <p class="notes">{html.escape(rec.website_audit_notes)}</p>
          <div class="card-foot">
            <span class="phone">{html.escape(rec.phone or 'No phone')}</span>
            <div class="actions">{gmb_btn}{web_btn}</div>
          </div>
        </div>""")

    page = f"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8" />
<title>GMB Leads Dashboard</title>
<style>
  body {{ font-family: system-ui, -apple-system, sans-serif; background: #f4f7f9; margin: 0; padding: 24px; color: #111827; }}
  h1 {{ margin: 0 0 20px; font-size: 22px; }}
  .grid {{ display: grid; grid-template-columns: repeat(auto-fill, minmax(360px, 1fr)); gap: 20px; }}
  .card {{ background: #fff; border: 1px solid #e5e7eb; border-radius: 16px; padding: 18px; box-shadow: 0 4px 14px rgba(0,0,0,0.04); display: flex; flex-direction: column; gap: 10px; }}
  .card-top {{ display: flex; justify-content: space-between; align-items: center; gap: 8px; }}
  .pill {{ font-size: 11px; font-weight: 600; padding: 4px 10px; border-radius: 999px; background: #eef2ff; color: #3730a3; }}
  .pill.modern {{ background: #dcfce7; color: #166534; }}
  .pill.old {{ background: #fee2e2; color: #991b1b; }}
  .pill.mod {{ background: #fef3c7; color: #92400e; }}
  h2 {{ margin: 0; font-size: 17px; line-height: 1.3; }}
  .sub {{ margin: 0; font-size: 12px; color: #6b7280; }}
  .shot {{ border-radius: 10px; overflow: hidden; border: 1px solid #e5e7eb; background: #0f172a; height: 190px; display: flex; align-items: center; justify-content: center; }}
  .shot img {{ width: 100%; height: 100%; object-fit: cover; object-position: top; }}
  .no-img {{ color: #94a3b8; font-size: 13px; }}
  .tags {{ display: flex; flex-wrap: wrap; gap: 6px; }}
  .tag {{ font-size: 11px; padding: 3px 8px; border-radius: 6px; border: 1px solid #e5e7eb; background: #f9fafb; color: #374151; }}
  .notes {{ margin: 0; font-size: 12px; color: #4b5563; }}
  .card-foot {{ display: flex; justify-content: space-between; align-items: center; margin-top: auto; padding-top: 8px; border-top: 1px solid #f3f4f6; }}
  .phone {{ font-size: 12px; font-weight: 600; color: #1f2937; }}
  .actions {{ display: flex; gap: 8px; }}
  .btn {{ font-size: 11px; font-weight: 600; padding: 6px 12px; border-radius: 999px; text-decoration: none; border: 1px solid #d1d5db; color: #111827; }}
  .btn.primary {{ background: #0f766e; color: #fff; border-color: #0f766e; }}
</style>
</head>
<body>
  <h1>GMB Leads Dashboard ({len(records)} leads)</h1>
  <div class="grid">{''.join(cards_html)}</div>
</body>
</html>"""

    with open(output_path, "w", encoding="utf-8") as f:
        f.write(page)
    print(f"[✓] Saved card dashboard to {output_path}")


def main():
    parser = argparse.ArgumentParser(
        description="Master GMB Extractor for 2nd/3rd page leads (<= 40 reviews)."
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
        "--target-leads",
        type=int,
        default=100,
        help="Stop once this many total leads are collected (default: 100)",
    )
    parser.add_argument(
        "--clear-sheet",
        action="store_true",
        help="Clear existing Google Sheet data before uploading",
    )
    parser.add_argument(
        "--cities",
        nargs="+",
        default=DEFAULT_CITIES,
        help="List of cities to scrape",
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
        help="Maximum rating allowed, exclusive (default: 5.1, i.e. any rating)",
    )
    parser.add_argument(
        "--output",
        default="dentists_all_cities.xlsx",
        help="Output Excel file (default: dentists_all_cities.xlsx)",
    )
    parser.add_argument(
        "--screenshots-dir",
        default="screenshots",
        help="Root directory for website screenshots (default: screenshots)",
    )
    parser.add_argument(
        "--headless",
        action="store_true",
        help="Run Chrome in headless mode",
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
        default=os.environ.get(
            "GAS_URL", "https://script.google.com/macros/s/YOUR_SCRIPT_ID/exec"
        ),
        help="Google Apps Script Web App URL to POST data to after the run (or set GAS_URL)",
    )

    args = parser.parse_args()
    driver = create_driver(headless=args.headless)
    all_records: List[GMBRecord] = []

    queries = [args.query] if args.query else args.niches
    try:
        for niche in queries:
            if len(all_records) >= args.target_leads:
                break
            for city in args.cities:
                if len(all_records) >= args.target_leads:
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
                    all_records.extend(city_records)
                    print(f"[*] Total leads collected so far: {len(all_records)}/{args.target_leads}")
                except Exception as e:
                    print(f"[!] Error scraping {niche} in {city}: {e}")
    finally:
        driver.quit()

    all_records = all_records[: args.target_leads]
    export_to_excel(all_records, args.output)
    export_to_html(all_records, "leads_dashboard.html")
    if args.gsheet_id:
        upload_to_google_sheets(all_records, args.gsheet_id, args.gsheet_creds)
    if args.gas_url and "YOUR_SCRIPT_ID" not in args.gas_url:
        upload_via_gas(all_records, args.gas_url, clear_all=args.clear_sheet)


if __name__ == "__main__":
    main()
