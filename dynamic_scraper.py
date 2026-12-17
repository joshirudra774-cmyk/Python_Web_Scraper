
import os
import re
import io
import csv
import time
import logging
import requests
import pdfplumber

from datetime import datetime, timezone
from urllib.parse import urljoin, urlparse, urldefrag
from bs4 import BeautifulSoup
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


# ============================================================
# CONFIGURATION
# ============================================================

REQUEST_TIMEOUT = (15, 120)

MAX_CRAWL_PAGES = 8
MAX_CRAWL_DEPTH = 2
MAX_CRAWL_ATTEMPTS = 24

MAX_PDFS = 3
MAX_PDF_SIZE = 12 * 1024 * 1024

REQUEST_DELAY = 0.25
OUTPUT_DIR = "output"

PRICE_PATTERN = re.compile(
    r"""
    (?:
        \$\s*\d[\d,]*(?:\.\d{1,2})?
        |
        USD\s*\d[\d,]*(?:\.\d{1,2})?
        |
        \d[\d,]*(?:\.\d{1,2})?\s*(?:USD|dollars?)
    )
    """,
    re.IGNORECASE | re.VERBOSE,
)

PRICE_NUMBER_PATTERN = re.compile(
    r"\d[\d,]*(?:\.\d{1,2})?"
)

MODALITY_PATTERN = re.compile(
    r"\b(MRI|MR|CT|CAT SCAN|PET|PET/CT|ULTRASOUND|XRAY|X-RAY|MAMMOGRAPHY)\b",
    re.IGNORECASE,
)

CONTRAST_PATTERN = re.compile(
    r"\b(with and without contrast|without contrast|with contrast|w/wo contrast|w/o contrast)\b",
    re.IGNORECASE,
)

ZIP_PATTERN = re.compile(
    r"\b\d{5}(?:-\d{4})?\b"
)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
)


# ============================================================
# SESSION
# ============================================================

def create_session():

    session = requests.Session()

    retry_strategy = Retry(
        total=3,
        connect=3,
        read=2,
        backoff_factor=0.8,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET", "HEAD"],
        respect_retry_after_header=True,
    )

    adapter = HTTPAdapter(
        max_retries=retry_strategy,
        pool_connections=20,
        pool_maxsize=20,
    )

    session.mount("http://", adapter)
    session.mount("https://", adapter)

    session.headers.update({
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/131.0.0.0 Safari/537.36"
        ),
        "Accept": (
            "text/html,application/xhtml+xml,"
            "application/pdf;q=0.9,*/*;q=0.8"
        ),
    })

    return session


# ============================================================
# GENERAL HELPERS
# ============================================================

def utc_now():
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def clean_text(value):

    if value is None:
        return ""

    value = str(value)
    value = re.sub(r"\s+", " ", value)

    return value.strip()


def normalize_url(url):

    url = clean_text(url)

    if not url:
        return ""

    if not url.startswith(("http://", "https://")):
        url = "https://" + url

    return urldefrag(url)[0].rstrip("/")


# British spelling compatibility for app.py
def normalise_url(url):
    return normalize_url(url)


def same_domain(url1, url2):

    try:

        domain1 = urlparse(url1).netloc.lower().replace("www.", "")
        domain2 = urlparse(url2).netloc.lower().replace("www.", "")

        return domain1 == domain2

    except Exception:
        return False


def safe_filename(value):

    value = clean_text(value)
    value = re.sub(r"[^\w\-]+", "_", value)

    return value.strip("_") or "scraped_data"


def extract_currency(text):

    text = text or ""

    if "$" in text or re.search(r"\bUSD\b", text, re.I):
        return "USD"

    if "€" in text or re.search(r"\bEUR\b", text, re.I):
        return "EUR"

    if "£" in text or re.search(r"\bGBP\b", text, re.I):
        return "GBP"

    if "₹" in text or re.search(r"\bINR\b", text, re.I):
        return "INR"

    return "USD"


def extract_prices(text):

    if not text:
        return []

    matches = PRICE_PATTERN.findall(text)
    prices = []

    for match in matches:

        number_match = PRICE_NUMBER_PATTERN.search(match)

        if not number_match:
            continue

        try:

            value = float(
                number_match.group().replace(",", "")
            )

            if value <= 0 or value > 1000000:
                continue

            prices.append({
                "display": clean_text(match),
                "value": value,
                "currency": extract_currency(match),
            })

        except (ValueError, TypeError):
            continue

    return prices


def detect_modality(text):

    match = MODALITY_PATTERN.search(text or "")

    if not match:
        return ""

    modality = match.group(1).upper()

    mapping = {
        "MR": "MRI",
        "CAT SCAN": "CT",
        "X-RAY": "XRAY",
    }

    return mapping.get(modality, modality)


def detect_contrast(text):

    match = CONTRAST_PATTERN.search(text or "")

    if not match:
        return ""

    return clean_text(match.group(1)).title()


# ============================================================
# LOCATION EXTRACTION
# ============================================================

def extract_location(text, soup=None):

    text = text or ""

    address = ""
    city = ""
    state = ""
    zip_code = ""

    if soup:

        address_tag = soup.find("address")

        if address_tag:

            address = clean_text(
                address_tag.get_text(" ", strip=True)
            )

    if not address:

        address_match = re.search(
            r"\d{1,6}\s+[\w\s.,#'-]+"
            r"(?:Street|St|Road|Rd|Avenue|Ave|"
            r"Boulevard|Blvd|Drive|Dr|Lane|Ln|"
            r"Way|Court|Ct)\b"
            r"[\w\s.,#'-]*",
            text,
            re.IGNORECASE,
        )

        if address_match:
            address = clean_text(address_match.group())

    zip_match = ZIP_PATTERN.search(text)

    if zip_match:
        zip_code = zip_match.group()

    return {
        "Address": address,
        "City": city,
        "State": state,
        "ZIP": zip_code,
        "Location Status": (
            "Found" if address or zip_code else "Not Found"
        ),
    }


# ============================================================
# SERVICE NAME CLEANING
# ============================================================

def clean_service_name(text):

    text = clean_text(text)
    text = PRICE_PATTERN.sub("", text)

    text = re.sub(
        r"\b(self pay|self-pay|cash price|cash rate|"
        r"pricing|price|cost|estimated cost)\b",
        "",
        text,
        flags=re.IGNORECASE,
    )

    text = re.sub(r"[\|\t]+", " ", text)
    text = re.sub(r"\s+", " ", text)

    return text.strip(" -:|,.")


def is_valid_service_name(service):

    service = clean_text(service)

    if len(service) < 3 or len(service) > 180:
        return False

    if not re.search(r"[A-Za-z]", service):
        return False

    unwanted = [
        "copyright",
        "privacy policy",
        "terms of use",
        "all rights reserved",
        "contact us",
        "learn more",
        "read more",
        "click here",
        "view all",
        "schedule appointment",
    ]

    if any(word in service.lower() for word in unwanted):
        return False

    if len(service.split()) > 25:
        return False

    return True


def detect_pricing_type(text):
    """Classify the context of a price without guessing when unclear."""
    value = clean_text(text).lower()
    self_pay = any(term in value for term in (
        "self-pay", "self pay", "cash price", "cash rate",
        "uninsured price", "prompt-pay", "prompt pay",
    ))
    hospital = any(term in value for term in (
        "hospital price", "hospital rate", "typical hospital",
        "hospital charge", "gross charge", "chargemaster",
        "hospital comparison", "hospital cost",
    ))
    insurance = any(term in value for term in (
        "insurance rate", "insured price", "insurance reimbursement",
        "negotiated rate", "payer rate",
    ))
    if sum((self_pay, hospital, insurance)) > 1:
        return "Mixed/Unclear"
    if hospital:
        return "Hospital Reference"
    if insurance:
        return "Insurance Reference"
    if self_pay:
        return "Self-Pay"
    return "Unspecified"


# ============================================================
# RECORD MANAGEMENT
# ============================================================

def add_record(
    records,
    service,
    price,
    source_url,
    fetched_at,
    location_data=None,
    modality=None,
    contrast=None,
    pricing_type="",
):

    service = clean_service_name(service)

    if not is_valid_service_name(service) or not price:
        return

    try:
        numeric_price = float(price["value"])
    except (ValueError, TypeError, KeyError):
        return

    if numeric_price <= 0:
        return

    location_data = location_data or {}

    # Do not store a price when the surrounding source text mixes
    # incompatible pricing contexts (for example, a center self-pay
    # amount beside a general hospital-cost comparison). Keeping such
    # a value would make later comparisons unreliable.
    resolved_pricing_type = (
        clean_text(pricing_type) or detect_pricing_type(service)
    )
    if resolved_pricing_type == "Mixed/Unclear":
        logging.info(
            "Skipping ambiguous mixed-context price for service: %s",
            service,
        )
        return

    record = {
        "Service": service,
        "Price": price.get("display", ""),
        "Numeric Price": numeric_price,
        "Min Price": numeric_price,
        "Max Price": numeric_price,
        "Currency": price.get("currency", "USD"),

        "Modality": modality or detect_modality(service),
        "Contrast": contrast or detect_contrast(service),

        "Source": source_url,
        "Fetched At": fetched_at,

        "Address": location_data.get("Address", ""),
        "City": location_data.get("City", ""),
        "State": location_data.get("State", ""),
        "ZIP": location_data.get("ZIP", ""),
        "Location Status": location_data.get(
            "Location Status", "Not Found"
        ),

        "Pricing Type": resolved_pricing_type,

        # Only verified, price-specific source evidence.
        "Source Price Changed At": None,
        "Source Price Change Evidence": None,
    }

    records.append(record)


# ============================================================
# HTML EXTRACTION
# ============================================================

def extract_from_html(html, source_url, fetched_at):

    records = []
    soup = BeautifulSoup(html, "html.parser")

    for element in soup([
        "script", "style", "noscript",
        "svg", "header", "footer", "nav"
    ]):
        element.decompose()

    page_text = clean_text(
        soup.get_text(" ", strip=True)
    )

    location_data = extract_location(page_text, soup)

    # TABLE EXTRACTION: keep each price tied to its own column/context.
    for table in soup.find_all("table"):
        header_by_col = []
        for row in table.find_all("tr"):
            cells = row.find_all(["td", "th"])
            if not cells:
                continue
            cell_texts = [clean_text(cell.get_text(" ", strip=True)) for cell in cells]
            if any(cell.name == "th" for cell in cells):
                header_by_col = cell_texts
                continue

            row_text = " ".join(cell_texts)
            service = ""
            for cell_text in cell_texts:
                cleaned = clean_service_name(cell_text)
                if is_valid_service_name(cleaned) and not extract_prices(cell_text):
                    service = cleaned
                    break
            if not service:
                service = clean_service_name(PRICE_PATTERN.sub("", row_text))
            if not is_valid_service_name(service):
                continue

            for index, cell_text in enumerate(cell_texts):
                prices = extract_prices(cell_text)
                if not prices:
                    continue
                header = header_by_col[index] if index < len(header_by_col) else ""
                pricing_context = f"{header} {cell_text}"
                pricing_type = detect_pricing_type(pricing_context)
                if pricing_type == "Unspecified":
                    pricing_type = detect_pricing_type(row_text)
                for price in prices:
                    add_record(
                        records=records,
                        service=service,
                        price=price,
                        source_url=source_url,
                        fetched_at=fetched_at,
                        location_data=location_data,
                        modality=detect_modality(row_text),
                        contrast=detect_contrast(row_text),
                        pricing_type=pricing_type,
                    )

    # LIST AND PARAGRAPH EXTRACTION

    containers = soup.find_all([
        "li", "p", "div", "section", "article"
    ])

    for container in containers:

        text = clean_text(
            container.get_text(" ", strip=True)
        )

        if not text or len(text) > 700:
            continue

        prices = extract_prices(text)

        if not prices:
            continue

        service = clean_service_name(
            PRICE_PATTERN.sub("", text)
        )

        if not is_valid_service_name(service):
            continue

        for price in prices:

            add_record(
                records=records,
                service=service,
                price=price,
                source_url=source_url,
                fetched_at=fetched_at,
                location_data=location_data,
                modality=detect_modality(text),
                contrast=detect_contrast(text),
                pricing_type=detect_pricing_type(text),
            )

    # GENERAL TEXT EXTRACTION

    if not records:

        lines = [
            clean_text(line)
            for line in soup.get_text("\n").splitlines()
        ]

        for line in lines:

            if not line:
                continue

            prices = extract_prices(line)

            if not prices:
                continue

            service = clean_service_name(
                PRICE_PATTERN.sub("", line)
            )

            if not is_valid_service_name(service):
                continue

            for price in prices:

                add_record(
                    records=records,
                    service=service,
                    price=price,
                    source_url=source_url,
                    fetched_at=fetched_at,
                    location_data=location_data,
                    modality=detect_modality(line),
                    contrast=detect_contrast(line),
                    pricing_type=detect_pricing_type(line),
                )

    return records, soup


# ============================================================
# PDF EXTRACTION
# ============================================================

def extract_from_pdf(pdf_bytes, source_url, fetched_at):

    records = []

    try:

        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:

            for page in pdf.pages:

                text = page.extract_text()

                if not text:
                    continue

                lines = [
                    clean_text(line)
                    for line in text.splitlines()
                ]

                location_data = extract_location(text)

                for line in lines:

                    if not line:
                        continue

                    prices = extract_prices(line)

                    if not prices:
                        continue

                    service = clean_service_name(
                        PRICE_PATTERN.sub("", line)
                    )

                    if not is_valid_service_name(service):
                        continue

                    for price in prices:

                        add_record(
                            records=records,
                            service=service,
                            price=price,
                            source_url=source_url,
                            fetched_at=fetched_at,
                            location_data=location_data,
                            modality=detect_modality(line),
                            contrast=detect_contrast(line),
                            pricing_type=detect_pricing_type(line),
                        )

    except Exception as error:

        logging.warning(
            "PDF extraction failed for %s: %s",
            source_url,
            error,
        )

    return records


# ============================================================
# LINK DISCOVERY
# ============================================================

def discover_links(soup, base_url):

    html_links = []
    pdf_links = []

    if not soup:
        return html_links, pdf_links

    for anchor in soup.find_all("a", href=True):

        href = clean_text(anchor.get("href"))

        if not href or href.startswith((
            "mailto:", "tel:", "javascript:", "#"
        )):
            continue

        full_url = normalize_url(
            urljoin(base_url, href)
        )

        if not full_url or not same_domain(base_url, full_url):
            continue

        anchor_text = clean_text(
            anchor.get_text(" ", strip=True)
        ).lower()

        url_lower = full_url.lower()

        is_pdf = (
            ".pdf" in url_lower
            or "application/pdf" in anchor.get("type", "").lower()
        )

        keywords = [
            "price", "pricing", "cost", "self-pay",
            "self pay", "cash", "fee", "rate",
            "financial", "estimate", "imaging",
            "mri", "ct", "radiology",
        ]

        relevant = (
            any(word in url_lower for word in keywords)
            or any(word in anchor_text for word in keywords)
        )

        if is_pdf:
            pdf_links.append(full_url)

        elif relevant:
            html_links.append(full_url)

    return (
        list(dict.fromkeys(html_links)),
        list(dict.fromkeys(pdf_links)),
    )


# ============================================================
# HTTP REQUEST
# ============================================================

def fetch_url(session, url):

    try:

        response = session.get(
            url,
            timeout=REQUEST_TIMEOUT,
            allow_redirects=True,
        )

        response.raise_for_status()

        return response

    except requests.RequestException as error:

        logging.warning(
            "Request failed for %s: %s",
            url,
            error,
        )

        return None


# ============================================================
# PDF DOWNLOAD
# ============================================================

def download_pdf(session, pdf_url):

    try:

        response = session.get(
            pdf_url,
            timeout=REQUEST_TIMEOUT,
            stream=True,
        )

        response.raise_for_status()

        content_type = response.headers.get(
            "Content-Type", ""
        ).lower()

        content_length = response.headers.get("Content-Length")

        if content_length:

            try:

                if int(content_length) > MAX_PDF_SIZE:
                    logging.warning(
                        "PDF too large: %s", pdf_url
                    )
                    return None

            except ValueError:
                pass

        chunks = []
        total_size = 0

        for chunk in response.iter_content(
            chunk_size=64 * 1024
        ):

            if not chunk:
                continue

            total_size += len(chunk)

            if total_size > MAX_PDF_SIZE:
                logging.warning(
                    "PDF size limit exceeded: %s",
                    pdf_url,
                )
                return None

            chunks.append(chunk)

        content = b"".join(chunks)

        is_pdf = (
            content.startswith(b"%PDF")
            or "application/pdf" in content_type
            or pdf_url.lower().endswith(".pdf")
        )

        return content if is_pdf else None

    except requests.RequestException as error:

        logging.warning(
            "PDF download failed for %s: %s",
            pdf_url,
            error,
        )

        return None


# ============================================================
# DUPLICATE REMOVAL
# ============================================================

def remove_duplicates(records):

    unique = {}

    for record in records:

        key = (
            clean_text(record.get("Service")).lower(),
            record.get("Numeric Price"),
            record.get("Currency"),
            clean_text(record.get("Modality")).lower(),
            clean_text(record.get("Contrast")).lower(),
            clean_text(record.get("Pricing Type")).lower(),
            clean_text(record.get("Source")).lower(),
        )

        if key not in unique:
            unique[key] = record

    return list(unique.values())


# ============================================================
# PRICE GROUPING
# ============================================================

def group_price_ranges(records):
    """Keep source observations separate; never invent a range by unioning values."""
    return records


# ============================================================
# MAIN WEBSITE SCRAPER
# ============================================================

def scrape_website(url):

    url = normalize_url(url)

    if not url:

        return {
            "success": False,
            "url": url,
            "records": [],
            "record_count": 0,
            "message": "Invalid URL",
        }

    session = create_session()

    all_records = []
    visited_urls = set()
    pdf_urls = set()

    queue = [(url, 0)]
    attempts = 0

    try:

        while (
            queue
            and attempts < MAX_CRAWL_ATTEMPTS
            and len(visited_urls) < MAX_CRAWL_PAGES
        ):

            current_url, depth = queue.pop(0)
            current_url = normalize_url(current_url)

            if not current_url:
                continue

            if current_url in visited_urls:
                continue

            if not same_domain(url, current_url):
                continue

            visited_urls.add(current_url)
            attempts += 1

            logging.info(
                "Scraping page %s",
                current_url,
            )

            response = fetch_url(session, current_url)

            if response is None:
                continue

            fetched_at = utc_now()

            content_type = response.headers.get(
                "Content-Type", ""
            ).lower()

            if (
                "application/pdf" in content_type
                or current_url.lower().endswith(".pdf")
            ):

                all_records.extend(
                    extract_from_pdf(
                        response.content,
                        current_url,
                        fetched_at,
                    )
                )

                continue

            page_records, soup = extract_from_html(
                response.text,
                current_url,
                fetched_at,
            )

            all_records.extend(page_records)

            html_links, discovered_pdfs = discover_links(
                soup,
                current_url,
            )

            # PDF PROCESSING

            for pdf_url in discovered_pdfs:

                if len(pdf_urls) >= MAX_PDFS:
                    break

                if pdf_url in pdf_urls:
                    continue

                pdf_urls.add(pdf_url)

                logging.info(
                    "Downloading pricing PDF: %s",
                    pdf_url,
                )

                pdf_bytes = download_pdf(
                    session,
                    pdf_url,
                )

                if pdf_bytes:

                    all_records.extend(
                        extract_from_pdf(
                            pdf_bytes,
                            pdf_url,
                            utc_now(),
                        )
                    )

                time.sleep(REQUEST_DELAY)

            # HTML CRAWLING

            if depth < MAX_CRAWL_DEPTH:

                for link in html_links:

                    if link in visited_urls:
                        continue

                    if len(visited_urls) + len(queue) >= MAX_CRAWL_PAGES:
                        break

                    queue.append((link, depth + 1))

            time.sleep(REQUEST_DELAY)

    except Exception as error:

        logging.exception(
            "Unexpected scraping error for %s",
            url,
        )

        return {
            "success": False,
            "url": url,
            "records": [],
            "record_count": 0,
            "message": str(error),
        }

    finally:
        session.close()

    all_records = remove_duplicates(all_records)
    all_records = group_price_ranges(all_records)

    if all_records:

        return {
            "success": True,
            "url": url,
            "records": all_records,
            "record_count": len(all_records),
            "pages_visited": len(visited_urls),
            "pdfs_processed": len(pdf_urls),
            "message": "Scraping completed successfully",
        }

    return {
        "success": True,
        "url": url,
        "records": [],
        "record_count": 0,
        "pages_visited": len(visited_urls),
        "pdfs_processed": len(pdf_urls),
        "message": (
            "Website opened successfully, but no supported "
            "pricing data was detected."
        ),
    }


# ============================================================
# FLASK APP COMPATIBILITY
# ============================================================

def scrape_public_website(url):
    """
    Function imported by app.py.
    """
    return scrape_website(url)


# ============================================================
# CSV EXPORT
# ============================================================

def save_records_to_csv(records, filename=None):

    os.makedirs(
        OUTPUT_DIR,
        exist_ok=True,
    )

    if not filename:

        filename = (
            "scraped_pricing_"
            + datetime.now().strftime("%Y%m%d_%H%M%S")
            + ".csv"
        )

    filename = safe_filename(
        os.path.splitext(filename)[0]
    ) + ".csv"

    filepath = os.path.join(
        OUTPUT_DIR,
        filename,
    )

    if not records:
        return filepath

    fieldnames = list(records[0].keys())

    with open(
        filepath,
        "w",
        newline="",
        encoding="utf-8-sig",
    ) as csvfile:

        writer = csv.DictWriter(
            csvfile,
            fieldnames=fieldnames,
            extrasaction="ignore",
        )

        writer.writeheader()
        writer.writerows(records)

    return filepath


# ============================================================
# COMMAND LINE MAIN
# ============================================================

def main():

    import argparse

    parser = argparse.ArgumentParser(
        description="Dynamic Medical Imaging Pricing Scraper"
    )

    parser.add_argument(
        "url",
        nargs="?",
        help="Website URL to scrape",
    )

    parser.add_argument(
        "--output",
        default=None,
        help="Optional CSV output filename",
    )

    args = parser.parse_args()

    url = args.url

    if not url:

        url = input(
            "Enter medical imaging pricing website URL: "
        ).strip()

    if not url:

        print("Please provide a valid URL.")
        return

    print("\nStarting dynamic pricing scraper...")
    print("Website:", url)
    print("-" * 60)

    result = scrape_public_website(url)

    print("\nScraping Result")
    print("-" * 60)

    print("Status:", result["message"])
    print("Pages visited:", result.get("pages_visited", 0))
    print("PDFs processed:", result.get("pdfs_processed", 0))
    print("Records found:", result.get("record_count", 0))

    if result["records"]:

        output_path = save_records_to_csv(
            result["records"],
            args.output,
        )

        print("\nCSV saved successfully:")
        print(output_path)

    print("\nCompleted.")


if __name__ == "__main__":
    main()
