
import os
import re
import io
import csv
import json
import sqlite3
import threading

from datetime import datetime, timezone, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import urlparse

from flask import (
    Flask,
    request,
    jsonify,
    send_from_directory,
    render_template,
)

from werkzeug.utils import secure_filename
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from dynamic_scraper import (
    scrape_public_website,
    normalise_url,
    clean_text,
)


# ============================================================
# APPLICATION CONFIGURATION
# ============================================================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

OUTPUT_DIR = os.path.join(BASE_DIR, "output")
DATABASE_DIR = os.path.join(BASE_DIR, "database")

DATABASE_PATH = os.path.join(
    DATABASE_DIR,
    "medical_pricing.db",
)

os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(DATABASE_DIR, exist_ok=True)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024

MAX_WEBSITES = 50
MAX_FILES = 10
MAX_WORKERS = 6

MONITOR_INTERVAL_MINUTES = 60
SCHEDULER_CHECK_SECONDS = 30

ALLOWED_EXTENSIONS = {".csv", ".xlsx", ".xlsm"}

DATABASE_LOCK = threading.Lock()
MONITOR_LOCK = threading.Lock()

MONITOR_EXECUTOR = ThreadPoolExecutor(
    max_workers=MAX_WORKERS
)

MONITOR_IN_FLIGHT = set()
SCHEDULER_STARTED = False


# ============================================================
# DATABASE CONNECTION
# ============================================================

def get_db_connection():
    connection = sqlite3.connect(
        DATABASE_PATH,
        timeout=30,
    )

    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    connection.execute("PRAGMA journal_mode = WAL")

    return connection


def utc_now():
    return datetime.now(timezone.utc).isoformat(
        timespec="seconds"
    )


def add_missing_columns(connection, table_name, columns):
    """Safely add missing columns without deleting existing data."""

    existing = {
        row["name"]
        for row in connection.execute(
            f"PRAGMA table_info({table_name})"
        ).fetchall()
    }

    for column_name, column_definition in columns.items():
        if column_name not in existing:
            connection.execute(
                f"ALTER TABLE {table_name} "
                f"ADD COLUMN {column_name} {column_definition}"
            )


def initialize_database():
    """Create tables and safely migrate an existing database."""

    with get_db_connection() as connection:

        connection.executescript(
            """
            CREATE TABLE IF NOT EXISTS scrape_runs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                started_at TEXT NOT NULL,
                completed_at TEXT,
                total_websites INTEGER DEFAULT 0,
                successful_websites INTEGER DEFAULT 0,
                failed_websites INTEGER DEFAULT 0,
                total_records INTEGER DEFAULT 0
            );

            CREATE TABLE IF NOT EXISTS centers (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                website_url TEXT NOT NULL UNIQUE,
                center_name TEXT,
                address TEXT,
                city TEXT,
                state TEXT,
                zip TEXT,
                location_status TEXT,
                first_seen TEXT,
                last_seen TEXT
            );

            CREATE TABLE IF NOT EXISTS pricing_records (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                run_id INTEGER NOT NULL,
                center_id INTEGER NOT NULL,
                service TEXT NOT NULL,
                normalized_service TEXT NOT NULL,
                price TEXT NOT NULL,
                min_price REAL,
                max_price REAL,
                currency TEXT DEFAULT 'USD',
                modality TEXT,
                contrast TEXT,
                source_url TEXT,
                fetched_at TEXT,
                FOREIGN KEY(run_id) REFERENCES scrape_runs(id),
                FOREIGN KEY(center_id) REFERENCES centers(id)
            );

            CREATE TABLE IF NOT EXISTS price_changes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                run_id INTEGER NOT NULL,
                center_id INTEGER NOT NULL,
                service TEXT NOT NULL,
                modality TEXT,
                contrast TEXT,
                previous_min REAL,
                previous_max REAL,
                current_min REAL,
                current_max REAL,
                difference REAL,
                percentage_change REAL,
                change_type TEXT,
                previous_date TEXT,
                current_date TEXT,
                FOREIGN KEY(run_id) REFERENCES scrape_runs(id),
                FOREIGN KEY(center_id) REFERENCES centers(id)
            );

            CREATE TABLE IF NOT EXISTS monitoring (
                center_id INTEGER PRIMARY KEY,
                enabled INTEGER DEFAULT 1,
                interval_minutes INTEGER DEFAULT 60,
                next_check_at TEXT,
                last_checked_at TEXT,
                last_status TEXT DEFAULT 'Pending',
                last_error TEXT,
                FOREIGN KEY(center_id) REFERENCES centers(id)
            );

            CREATE INDEX IF NOT EXISTS idx_pricing_center
            ON pricing_records(center_id);

            CREATE INDEX IF NOT EXISTS idx_pricing_run
            ON pricing_records(run_id);

            CREATE INDEX IF NOT EXISTS idx_changes_run
            ON price_changes(run_id);

            CREATE INDEX IF NOT EXISTS idx_monitoring_next
            ON monitoring(enabled, next_check_at);
            """
        )

        # Existing database migrations.
        add_missing_columns(
            connection,
            "centers",
            {
                "address_source_url": "TEXT",
                "address_confidence": "TEXT",
                "address_verified_at": "TEXT",
            },
        )

        add_missing_columns(
            connection,
            "pricing_records",
            {
                "pricing_type": "TEXT",
            },
        )

        add_missing_columns(
            connection,
            "price_changes",
            {
                "currency": "TEXT DEFAULT 'USD'",
                "previous_source_url": "TEXT",
                "current_source_url": "TEXT",
                "detected_at": "TEXT",
                "min_difference": "REAL",
                "max_difference": "REAL",
                "previous_run_id": "INTEGER",

                # Website-reported price update information.
                "source_price_changed_at": "TEXT",
                "source_price_change_evidence": "TEXT",
                "is_verified": "INTEGER DEFAULT 0",
                "verification_status": "TEXT DEFAULT 'legacy_unverified'",
            },
        )


initialize_database()


# ============================================================
# GENERAL HELPERS
# ============================================================

def allowed_file(filename):
    return os.path.splitext(filename)[1].lower() in ALLOWED_EXTENSIONS


def normalize_service_name(service):
    service = clean_text(service).lower()
    service = re.sub(r"[^a-z0-9]+", " ", service)
    service = re.sub(r"\s+", " ", service)
    return service.strip()


def safe_filename(value):
    value = secure_filename(value)

    if not value:
        value = "report"

    return value[:100]


def normalize_website_url(url):
    url = normalise_url(url)

    if not url:
        return ""

    parsed = urlparse(url)

    if not parsed.hostname:
        return ""

    return url.rstrip("/")


def extract_urls_from_text(text):
    if not text:
        return []

    text = text.strip()

    try:
        parsed = json.loads(text)

        if isinstance(parsed, list):
            return [
                str(item).strip()
                for item in parsed
                if str(item).strip()
            ]

    except Exception:
        pass

    urls = re.split(r"[\n,;\s]+", text)

    return [
        item.strip().strip('"').strip("'")
        for item in urls
        if item.strip()
    ]


def deduplicate_urls(urls):
    unique = []
    seen = set()

    for raw_url in urls:
        url = normalize_website_url(raw_url)

        if not url or url in seen:
            continue

        seen.add(url)
        unique.append(url)

    return unique


def safe_float(value):
    try:
        if value is None or value == "":
            return None

        return float(value)

    except (ValueError, TypeError):
        return None


def calculate_percentage_change(previous, current):
    if previous is None or previous == 0:
        return None

    return round(
        ((current - previous) / abs(previous)) * 100,
        2,
    )


# ============================================================
# CSV / EXCEL URL IMPORT
# ============================================================

def extract_urls_from_csv(file_storage):
    urls = []

    file_storage.stream.seek(0)
    content = file_storage.stream.read()

    text = content.decode("utf-8-sig", errors="replace")
    reader = csv.reader(io.StringIO(text))

    for row in reader:
        for cell in row:
            value = clean_text(cell)

            if value.lower().startswith(("http://", "https://")):
                urls.append(value)

    return urls


def extract_urls_from_excel(file_storage):
    urls = []

    file_storage.stream.seek(0)

    workbook = load_workbook(
        file_storage.stream,
        read_only=True,
        data_only=True,
    )

    try:
        for sheet in workbook.worksheets:
            for row in sheet.iter_rows(values_only=True):
                for cell in row:
                    if not cell:
                        continue

                    value = clean_text(cell)

                    if value.lower().startswith(("http://", "https://")):
                        urls.append(value)

    finally:
        workbook.close()

    return urls


def extract_urls_from_uploaded_file(file_storage):
    filename = file_storage.filename or ""

    if not allowed_file(filename):
        raise ValueError(
            f"Unsupported file format: {filename}"
        )

    extension = os.path.splitext(filename)[1].lower()

    if extension == ".csv":
        return extract_urls_from_csv(file_storage)

    return extract_urls_from_excel(file_storage)


# ============================================================
# LOCATION AND CENTER DATABASE OPERATIONS
# ============================================================

def get_location_data(records, location_data=None):

    empty_location = {
        "Address": "",
        "City": "",
        "State": "",
        "ZIP": "",
        "Location Status": "Not Found",
        "Address Source URL": "",
        "Address Confidence": "",
        "Address Verified At": "",
    }

    def get_value(data, *keys):
        if not isinstance(data, dict):
            return ""

        for key in keys:
            value = clean_text(data.get(key))

            if value:
                return value

        return ""

    if isinstance(location_data, dict):

        status = get_value(
            location_data,
            "Location Status",
            "location_status",
            "status",
        ) or "Not Found"

        source_url = get_value(
            location_data,
            "Address Source URL",
            "address_source_url",
            "Source",
            "source_url",
            "Source URL",
        )

        confidence = get_value(
            location_data,
            "Address Confidence",
            "address_confidence",
            "Confidence",
            "confidence",
        )

        verified_at = get_value(
            location_data,
            "Address Verified At",
            "address_verified_at",
            "Verified At",
            "verified_at",
        )

        if status.lower() in (
            "multiple locations",
            "ambiguous",
            "multiple",
        ):
            return {
                **empty_location,
                "Location Status": "Multiple Locations",
                "Address Source URL": source_url,
                "Address Confidence": confidence,
                "Address Verified At": verified_at,
            }

        candidate = {
            "Address": get_value(
                location_data, "Address", "address"
            ),
            "City": get_value(
                location_data, "City", "city"
            ),
            "State": get_value(
                location_data, "State", "state"
            ),
            "ZIP": get_value(
                location_data,
                "ZIP",
                "Zip",
                "zip",
                "postal_code",
            ),
            "Location Status": status,
            "Address Source URL": source_url,
            "Address Confidence": confidence,
            "Address Verified At": verified_at,
        }

        if any(
            candidate[key]
            for key in ("Address", "City", "State", "ZIP")
        ):
            return candidate

        if status.lower() not in ("", "not found", "unknown"):
            return candidate

    for record in records:

        if not isinstance(record, dict):
            continue

        candidate = {
            "Address": get_value(
                record, "Address", "address"
            ),
            "City": get_value(
                record, "City", "city"
            ),
            "State": get_value(
                record, "State", "state"
            ),
            "ZIP": get_value(
                record, "ZIP", "Zip", "zip"
            ),
            "Location Status": get_value(
                record,
                "Location Status",
                "location_status",
            ) or "Found",
            "Address Source URL": get_value(
                record,
                "Address Source URL",
                "address_source_url",
                "Source",
                "source_url",
            ),
            "Address Confidence": get_value(
                record,
                "Address Confidence",
                "address_confidence",
                "Confidence",
                "confidence",
            ),
            "Address Verified At": get_value(
                record,
                "Address Verified At",
                "address_verified_at",
                "Verified At",
                "verified_at",
            ),
        }

        if any(
            candidate[key]
            for key in ("Address", "City", "State", "ZIP")
        ):
            return candidate

    return empty_location


def get_or_create_center(
    connection,
    website_url,
    records,
    location_data=None,
):
    website_url = normalize_website_url(website_url)

    center_name = urlparse(website_url).hostname or website_url

    now = utc_now()
    location = get_location_data(records, location_data)

    location_status = location["Location Status"]

    is_multiple = (
        location_status.lower() == "multiple locations"
    )

    location_verified_at = (
        location["Address Verified At"]
        or (now if location["Address"] else "")
    )

    existing = connection.execute(
        """
        SELECT id FROM centers
        WHERE website_url = ?
        """,
        (website_url,),
    ).fetchone()

    if existing:
        center_id = existing["id"]

        if is_multiple:
            connection.execute(
                """
                UPDATE centers
                SET
                    address = '',
                    city = '',
                    state = '',
                    zip = '',
                    location_status = 'Multiple Locations',
                    address_source_url = ?,
                    address_confidence = ?,
                    address_verified_at = NULL,
                    last_seen = ?
                WHERE id = ?
                """,
                (
                    location["Address Source URL"],
                    location["Address Confidence"],
                    now,
                    center_id,
                ),
            )

        else:
            connection.execute(
                """
                UPDATE centers
                SET
                    address = CASE WHEN ? != '' THEN ? ELSE address END,
                    city = CASE WHEN ? != '' THEN ? ELSE city END,
                    state = CASE WHEN ? != '' THEN ? ELSE state END,
                    zip = CASE WHEN ? != '' THEN ? ELSE zip END,
                    location_status = CASE
                        WHEN ? NOT IN ('', 'Not Found')
                        THEN ?
                        ELSE location_status
                    END,
                    address_source_url = CASE
                        WHEN ? != '' THEN ?
                        ELSE address_source_url
                    END,
                    address_confidence = CASE
                        WHEN ? != '' THEN ?
                        ELSE address_confidence
                    END,
                    address_verified_at = CASE
                        WHEN ? != '' THEN ?
                        ELSE address_verified_at
                    END,
                    last_seen = ?
                WHERE id = ?
                """,
                (
                    location["Address"], location["Address"],
                    location["City"], location["City"],
                    location["State"], location["State"],
                    location["ZIP"], location["ZIP"],
                    location_status, location_status,
                    location["Address Source URL"],
                    location["Address Source URL"],
                    location["Address Confidence"],
                    location["Address Confidence"],
                    location_verified_at,
                    location_verified_at,
                    now,
                    center_id,
                ),
            )

        return center_id

    cursor = connection.execute(
        """
        INSERT INTO centers (
            website_url,
            center_name,
            address,
            city,
            state,
            zip,
            location_status,
            first_seen,
            last_seen,
            address_source_url,
            address_confidence,
            address_verified_at
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            website_url,
            center_name,
            location["Address"],
            location["City"],
            location["State"],
            location["ZIP"],
            location_status,
            now,
            now,
            location["Address Source URL"],
            location["Address Confidence"],
            location_verified_at or None,
        ),
    )

    return cursor.lastrowid


# ============================================================
# MONITORING REGISTRATION
# ============================================================

def register_center_for_monitoring(connection, center_id):

    now = datetime.now(timezone.utc)

    next_check = (
        now + timedelta(minutes=MONITOR_INTERVAL_MINUTES)
    ).isoformat(timespec="seconds")

    connection.execute(
        """
        INSERT OR IGNORE INTO monitoring (
            center_id,
            enabled,
            interval_minutes,
            next_check_at,
            last_status
        )
        VALUES (?, 1, ?, ?, 'Pending')
        """,
        (
            center_id,
            MONITOR_INTERVAL_MINUTES,
            next_check,
        ),
    )


# ============================================================
# PRICE HISTORY AND COMPARISON
# ============================================================

def find_previous_record(
    connection, center_id, normalized_service, modality, contrast,
    currency, pricing_type, source_url, current_run_id,
):
    """Return prior observations without combining separate prices into a fake range."""
    previous_run = connection.execute(
        """
        SELECT p.run_id
        FROM pricing_records p
        JOIN scrape_runs sr ON sr.id = p.run_id
        WHERE p.center_id = ? AND p.normalized_service = ?
          AND COALESCE(p.modality, '') = ?
          AND COALESCE(p.contrast, '') = ?
          AND COALESCE(p.currency, 'USD') = ?
          AND COALESCE(p.pricing_type, '') = ?
          AND COALESCE(p.source_url, '') = ?
          AND p.run_id != ? AND sr.completed_at IS NOT NULL
        ORDER BY sr.id DESC LIMIT 1
        """,
        (center_id, normalized_service, modality or "", contrast or "",
         currency or "USD", pricing_type or "", source_url or "", current_run_id),
    ).fetchone()
    if not previous_run:
        return None

    rows = connection.execute(
        """
        SELECT id, min_price, max_price, fetched_at, source_url, run_id
        FROM pricing_records
        WHERE center_id = ? AND normalized_service = ?
          AND COALESCE(modality, '') = ? AND COALESCE(contrast, '') = ?
          AND COALESCE(currency, 'USD') = ? AND COALESCE(pricing_type, '') = ?
          AND COALESCE(source_url, '') = ? AND run_id = ?
        ORDER BY id DESC
        """,
        (center_id, normalized_service, modality or "", contrast or "",
         currency or "USD", pricing_type or "", source_url or "",
         previous_run["run_id"]),
    ).fetchall()
    if not rows:
        return None

    observations = []
    for row in rows:
        lo, hi = safe_float(row["min_price"]), safe_float(row["max_price"])
        if lo is not None and hi is not None:
            observations.append((lo, hi))

    latest = rows[0]
    distinct = set(observations)
    return {
        "min_price": observations[0][0] if len(distinct) == 1 and observations else None,
        "max_price": observations[0][1] if len(distinct) == 1 and observations else None,
        "ambiguous": len(distinct) != 1 or not observations,
        "fetched_at": latest["fetched_at"],
        "source_url": latest["source_url"],
        "run_id": latest["run_id"],
    }


def save_pricing_records(
    run_id,
    website_url,
    records,
    location_data=None,
):
    """
    Save pricing records and compare price ranges.

    Observation timestamps and website-reported price update
    timestamps are stored separately.
    """

    changes = []

    with DATABASE_LOCK:
        with get_db_connection() as connection:

            center_id = get_or_create_center(
                connection,
                website_url,
                records,
                location_data,
            )

            register_center_for_monitoring(
                connection,
                center_id,
            )

            prepared_records = []

            for record in records:

                if not isinstance(record, dict):
                    continue

                service = clean_text(record.get("Service"))
                price = clean_text(record.get("Price"))

                if not service or not price:
                    continue

                minimum = safe_float(record.get("Min Price"))
                maximum = safe_float(record.get("Max Price"))

                if minimum is None:
                    minimum = safe_float(
                        record.get("Numeric Price")
                    )

                if maximum is None:
                    maximum = minimum

                if minimum is None or maximum is None:
                    continue

                if minimum < 0 or maximum < minimum:
                    continue

                modality = clean_text(record.get("Modality"))
                contrast = clean_text(record.get("Contrast"))

                currency = (
                    clean_text(record.get("Currency")) or "USD"
                )

                pricing_type = clean_text(
                    record.get("Pricing Type")
                )

                normalized_service = normalize_service_name(service)

                if not normalized_service:
                    continue

                fetched_at = clean_text(
                    record.get("Fetched At")
                ) or utc_now()

                source_url = clean_text(
                    record.get("Source")
                ) or website_url

                # These fields must only contain explicit,
                # price-specific evidence from the source website.
                source_price_changed_at = clean_text(
                    record.get("Source Price Changed At")
                ) or None

                source_price_change_evidence = clean_text(
                    record.get("Source Price Change Evidence")
                ) or None

                prepared_records.append({
                    "service": service,
                    "price": price,
                    "minimum": minimum,
                    "maximum": maximum,
                    "modality": modality,
                    "contrast": contrast,
                    "currency": currency,
                    "pricing_type": pricing_type,
                    "normalized_service": normalized_service,
                    "fetched_at": fetched_at,
                    "source_url": source_url,
                    "source_price_changed_at": source_price_changed_at,
                    "source_price_change_evidence": source_price_change_evidence,
                })

            # Insert every valid pricing record.
            for item in prepared_records:
                connection.execute(
                    """
                    INSERT INTO pricing_records (
                        run_id,
                        center_id,
                        service,
                        normalized_service,
                        price,
                        min_price,
                        max_price,
                        currency,
                        modality,
                        contrast,
                        source_url,
                        fetched_at,
                        pricing_type
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        run_id,
                        center_id,
                        item["service"],
                        item["normalized_service"],
                        item["price"],
                        item["minimum"],
                        item["maximum"],
                        item["currency"],
                        item["modality"],
                        item["contrast"],
                        item["source_url"],
                        item["fetched_at"],
                        item["pricing_type"],
                    ),
                )

            # Compare only unambiguous, directly comparable observations.
            grouped = {}
            for item in prepared_records:
                key = (
                    item["normalized_service"], item["modality"],
                    item["contrast"], item["currency"],
                    item["pricing_type"], item["source_url"],
                )
                grouped.setdefault(key, []).append(item)

            for key, items in grouped.items():
                (normalized_service, modality, contrast, currency,
                 pricing_type, source_url) = key

                # Multiple distinct observations for the same comparison key
                # are ambiguous. Do not combine them into a synthetic range.
                distinct_current = {
                    (item["minimum"], item["maximum"]) for item in items
                }
                current_item = max(
                    items,
                    key=lambda item: (item.get("fetched_at") or ""),
                )
                current_min = current_item["minimum"]
                current_max = current_item["maximum"]

                previous = find_previous_record(
                    connection, center_id, normalized_service, modality,
                    contrast, currency, pricing_type, source_url, run_id,
                )
                if previous is None:
                    continue

                previous_min = previous["min_price"]
                previous_max = previous["max_price"]

                ambiguous = (
                    len(distinct_current) != 1
                    or previous.get("ambiguous", False)
                    or previous_min is None
                    or previous_max is None
                    or current_min is None
                    or current_max is None
                    or current_min != current_max
                    or previous_min != previous_max
                )

                if ambiguous:
                    change_type = "Needs Verification"
                    difference = None
                    percentage = None
                    min_difference = None
                    max_difference = None
                    is_verified = 0
                    verification_status = "needs_verification"
                else:
                    difference = round(current_min - previous_min, 2)
                    percentage = calculate_percentage_change(
                        previous_min, current_min
                    )
                    min_difference = difference
                    max_difference = difference
                    is_verified = 1
                    verification_status = "verified"

                    if difference > 0:
                        change_type = "Increased"
                    elif difference < 0:
                        change_type = "Decreased"
                    else:
                        change_type = "No Change"

                detected_at = utc_now()
                source_price_changed_at = current_item["source_price_changed_at"]
                source_price_change_evidence = current_item["source_price_change_evidence"]

                connection.execute(
                    """
                    INSERT INTO price_changes (
                        run_id, center_id, service, modality, contrast,
                        previous_min, previous_max, current_min, current_max,
                        difference, percentage_change, change_type,
                        previous_date, current_date, currency,
                        previous_source_url, current_source_url, detected_at,
                        min_difference, max_difference, previous_run_id,
                        source_price_changed_at, source_price_change_evidence,
                        is_verified, verification_status
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                            ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        run_id, center_id, current_item["service"],
                        modality, contrast, previous_min, previous_max,
                        current_min, current_max, difference, percentage,
                        change_type, previous["fetched_at"],
                        current_item["fetched_at"], currency,
                        previous["source_url"], current_item["source_url"],
                        detected_at, min_difference, max_difference,
                        previous["run_id"], source_price_changed_at,
                        source_price_change_evidence, is_verified,
                        verification_status,
                    ),
                )

                changes.append({
                    "website_url": website_url,
                    "center_id": center_id,
                    "service": current_item["service"],
                    "modality": modality,
                    "contrast": contrast,
                    "currency": currency,
                    "previous_min": previous_min,
                    "previous_max": previous_max,
                    "current_min": current_min,
                    "current_max": current_max,
                    "difference": difference,
                    "min_difference": min_difference,
                    "max_difference": max_difference,
                    "percentage_change": percentage,
                    "change_type": change_type,
                    "verification_status": verification_status,
                    "is_verified": is_verified,
                    "previous_date": previous["fetched_at"],
                    "current_date": current_item["fetched_at"],
                    "detected_at": detected_at,
                    "source_price_changed_at": source_price_changed_at,
                    "source_price_change_evidence": source_price_change_evidence,
                    "previous_source_url": previous["source_url"],
                    "current_source_url": current_item["source_url"],
                })

    return changes


# ============================================================
# DATA QUALITY CHECKER
# ============================================================

def check_data_quality(records):
    issues = []
    seen = set()

    for index, record in enumerate(records, start=1):

        service = clean_text(record.get("Service"))
        price = clean_text(record.get("Price"))

        if not service:
            issues.append({
                "record": index,
                "issue": "Missing service name",
                "severity": "High",
            })

        if not price:
            issues.append({
                "record": index,
                "issue": "Missing price",
                "severity": "High",
            })

        if not clean_text(record.get("Source")):
            issues.append({
                "record": index,
                "issue": "Missing source URL",
                "severity": "Medium",
            })

        if not clean_text(record.get("Modality")):
            issues.append({
                "record": index,
                "issue": "Missing modality",
                "severity": "Low",
            })

        key = (
            service.lower(),
            price.lower(),
            clean_text(record.get("Source")).lower(),
        )

        if key in seen:
            issues.append({
                "record": index,
                "issue": "Duplicate pricing record",
                "severity": "Medium",
            })

        seen.add(key)

        minimum = safe_float(record.get("Min Price"))
        maximum = safe_float(record.get("Max Price"))

        if minimum is not None and minimum < 0:
            issues.append({
                "record": index,
                "issue": "Negative price value",
                "severity": "High",
            })

        if (
            minimum is not None
            and maximum is not None
            and maximum < minimum
        ):
            issues.append({
                "record": index,
                "issue": "Maximum price is below minimum price",
                "severity": "High",
            })

        if minimum == 0:
            issues.append({
                "record": index,
                "issue": "Zero price needs verification",
                "severity": "Medium",
            })

    return issues


# ============================================================
# EXCEL REPORT GENERATION
# ============================================================

def style_worksheet(worksheet):

    header_fill = PatternFill(
        fill_type="solid",
        fgColor="17365D",
    )

    header_font = Font(
        bold=True,
        color="FFFFFF",
    )

    for cell in worksheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
        )

    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions

    for column in worksheet.columns:
        max_length = 0
        column_letter = get_column_letter(column[0].column)

        for cell in column:
            max_length = max(
                max_length,
                len(str(cell.value or "")),
            )

        worksheet.column_dimensions[column_letter].width = min(
            max(max_length + 3, 14),
            45,
        )


def write_sheet(workbook, title, headers, rows):

    worksheet = workbook.create_sheet(title)
    worksheet.append(headers)

    for row in rows:
        worksheet.append(row)

    style_worksheet(worksheet)

    return worksheet


def create_excel_report(
    records,
    changes,
    quality_issues,
    website_results,
    run_id,
):

    workbook = Workbook()

    summary = workbook.active
    summary.title = "Dashboard Summary"
    summary.append(["Metric", "Value"])

    successful = sum(
        1 for item in website_results
        if item.get("status") == "success"
    )

    failed = sum(
        1 for item in website_results
        if item.get("status") == "failed"
    )

    no_pricing = sum(
        1 for item in website_results
        if item.get("status") == "no_pricing"
    )

    summary_rows = [
        ["Scrape Run ID", run_id],
        ["Generated At", utc_now()],
        ["Total Websites", len(website_results)],
        ["Successful Websites", successful],
        ["Failed Websites", failed],
        ["Websites Without Pricing", no_pricing],
        ["Total Pricing Records", len(records)],
        ["Detected Price Changes", len(changes)],
        ["Data Quality Issues", len(quality_issues)],
    ]

    for row in summary_rows:
        summary.append(row)

    style_worksheet(summary)

    detailed_headers = [
        "Website",
        "Service",
        "Price",
        "Min Price",
        "Max Price",
        "Currency",
        "Modality",
        "Contrast",
        "Address",
        "City",
        "State",
        "ZIP",
        "Source",
        "Fetched At",
    ]

    detailed_rows = [
        [
            record.get("Website", ""),
            record.get("Service", ""),
            record.get("Price", ""),
            record.get("Min Price"),
            record.get("Max Price"),
            record.get("Currency", "USD"),
            record.get("Modality", ""),
            record.get("Contrast", ""),
            record.get("Address", ""),
            record.get("City", ""),
            record.get("State", ""),
            record.get("ZIP", ""),
            record.get("Source", ""),
            record.get("Fetched At", ""),
        ]
        for record in records
    ]

    write_sheet(
        workbook,
        "Detailed Records",
        detailed_headers,
        detailed_rows,
    )

    change_headers = [
        "Website",
        "Service",
        "Modality",
        "Contrast",
        "Currency",
        "Previous Min",
        "Previous Max",
        "Current Min",
        "Current Max",
        "Difference",
        "Min Difference",
        "Max Difference",
        "Percentage Change",
        "Change Type",
        "Previous Observed At",
        "Current Observed At",
        "Change Detected At",
        "Website Price Update Time",
        "Price Update Evidence",
        "Previous Source",
        "Current Source",
    ]

    change_rows = [
        [
            item.get("website_url"),
            item.get("service"),
            item.get("modality"),
            item.get("contrast"),
            item.get("currency"),
            item.get("previous_min"),
            item.get("previous_max"),
            item.get("current_min"),
            item.get("current_max"),
            item.get("difference"),
            item.get("min_difference"),
            item.get("max_difference"),
            item.get("percentage_change"),
            item.get("change_type"),
            item.get("previous_date"),
            item.get("current_date"),
            item.get("detected_at"),
            item.get("source_price_changed_at"),
            item.get("source_price_change_evidence"),
            item.get("previous_source_url"),
            item.get("current_source_url"),
        ]
        for item in changes
    ]

    write_sheet(
        workbook,
        "Price Changes",
        change_headers,
        change_rows,
    )

    with get_db_connection() as connection:
        centers = connection.execute(
            """
            SELECT *
            FROM centers
            ORDER BY state, city, center_name
            """
        ).fetchall()

    location_headers = [
        "Website",
        "Center",
        "Address",
        "City",
        "State",
        "ZIP",
        "Location Status",
        "Address Source",
        "Address Confidence",
        "Address Verified At",
    ]

    location_rows = [
        [
            center["website_url"],
            center["center_name"],
            center["address"],
            center["city"],
            center["state"],
            center["zip"],
            center["location_status"],
            center["address_source_url"],
            center["address_confidence"],
            center["address_verified_at"],
        ]
        for center in centers
    ]

    write_sheet(
        workbook,
        "Locations",
        location_headers,
        location_rows,
    )

    quality_rows = [
        [
            issue.get("record"),
            issue.get("issue"),
            issue.get("severity"),
        ]
        for issue in quality_issues
    ]

    write_sheet(
        workbook,
        "Data Quality",
        ["Record Number", "Issue", "Severity"],
        quality_rows,
    )

    filename = f"medical_pricing_report_{run_id}.xlsx"
    filepath = os.path.join(OUTPUT_DIR, filename)

    workbook.save(filepath)

    return filename


def create_csv_report(records, website_url, run_id):

    filename = (
        f"{safe_filename(urlparse(website_url).hostname)}_"
        f"{run_id}.csv"
    )

    filepath = os.path.join(OUTPUT_DIR, filename)

    fields = [
        "Website",
        "Service",
        "Price",
        "Min Price",
        "Max Price",
        "Currency",
        "Modality",
        "Contrast",
        "Address",
        "City",
        "State",
        "ZIP",
        "Location Status",
        "Source",
        "Fetched At",
    ]

    with open(
        filepath,
        "w",
        newline="",
        encoding="utf-8-sig",
    ) as file:

        writer = csv.DictWriter(
            file,
            fieldnames=fields,
            extrasaction="ignore",
        )

        writer.writeheader()

        for record in records:
            row = dict(record)
            row["Website"] = website_url
            writer.writerow(row)

    return filename


# ============================================================
# SCRAPE ONE WEBSITE
# ============================================================

def scrape_one_website(url):

    result = {
        "url": url,
        "status": "failed",
        "message": "",
        "records": [],
        "location": None,
        "records_count": 0,
        "pages_checked": 0,
        "pdfs_checked": 0,
        "errors": [],
        "csv_file": None,
        "download_url": None,
    }

    try:
        scrape_result = scrape_public_website(url)

        if not isinstance(scrape_result, dict):
            raise ValueError(
                "Scraper returned an invalid response."
            )

        records = scrape_result.get("records", [])

        if not isinstance(records, list):
            records = []

        result["records"] = records
        result["location"] = scrape_result.get("location")

        result["records_count"] = len(records)

        result["pages_checked"] = scrape_result.get(
            "pages_checked", 0
        )

        result["pdfs_checked"] = scrape_result.get(
            "pdfs_checked", 0
        )

        result["errors"] = scrape_result.get("errors", [])

        if records:
            result["status"] = "success"
            result["message"] = (
                f"{len(records)} pricing records found."
            )

        else:
            result["status"] = "no_pricing"

            if result["location"]:
                result["message"] = (
                    "Location found, but no supported public "
                    "pricing data was found."
                )
            else:
                result["message"] = (
                    "Website checked, but no supported public "
                    "pricing data was found."
                )

    except Exception as error:
        result["status"] = "failed"
        result["message"] = str(error)

    return result


# ============================================================
# SCRAPE RUN DATABASE HELPERS
# ============================================================

def create_scrape_run(total_websites):

    with get_db_connection() as connection:
        cursor = connection.execute(
            """
            INSERT INTO scrape_runs (
                started_at,
                total_websites
            )
            VALUES (?, ?)
            """,
            (utc_now(), total_websites),
        )

        return cursor.lastrowid


def complete_scrape_run(
    run_id,
    successful_count,
    failed_count,
    total_records,
):

    with get_db_connection() as connection:
        connection.execute(
            """
            UPDATE scrape_runs
            SET
                completed_at = ?,
                successful_websites = ?,
                failed_websites = ?,
                total_records = ?
            WHERE id = ?
            """,
            (
                utc_now(),
                successful_count,
                failed_count,
                total_records,
                run_id,
            ),
        )


# ============================================================
# MAIN SCRAPING API
# ============================================================

@app.route("/api/scrape", methods=["POST"])
def api_scrape():

    manual_urls = extract_urls_from_text(
        request.form.get("urls", "")
    )

    uploaded_files = request.files.getlist("files")

    if not uploaded_files:
        single_file = request.files.get("file")

        if single_file:
            uploaded_files = [single_file]

    if len(uploaded_files) > MAX_FILES:
        return jsonify({
            "success": False,
            "error": f"Maximum {MAX_FILES} files are allowed.",
        }), 400

    file_urls = []

    try:
        for uploaded_file in uploaded_files:
            if uploaded_file.filename:
                file_urls.extend(
                    extract_urls_from_uploaded_file(uploaded_file)
                )

    except Exception as error:
        app.logger.exception("Uploaded file processing failed")

        return jsonify({
            "success": False,
            "error": f"File processing failed: {str(error)}",
        }), 400

    urls = deduplicate_urls(manual_urls + file_urls)

    if not urls:
        return jsonify({
            "success": False,
            "error": "Please enter URLs or upload a CSV/Excel file.",
        }), 400

    if len(urls) > MAX_WEBSITES:
        return jsonify({
            "success": False,
            "error": (
                f"Maximum {MAX_WEBSITES} unique websites "
                "are allowed per run."
            ),
        }), 400

    run_id = create_scrape_run(len(urls))

    website_results = []
    all_records = []
    all_changes = []
    all_quality_issues = []

    successful_count = 0
    failed_count = 0

    try:
        # Scrape websites concurrently.
        with ThreadPoolExecutor(
            max_workers=MAX_WORKERS
        ) as executor:

            future_map = {
                executor.submit(scrape_one_website, url): url
                for url in urls
            }

            for future in as_completed(future_map):
                url = future_map[future]

                try:
                    result = future.result()

                except Exception as error:
                    app.logger.exception(
                        "Unexpected worker failure for %s",
                        url,
                    )

                    result = {
                        "url": url,
                        "status": "failed",
                        "message": str(error),
                        "records": [],
                        "location": None,
                        "records_count": 0,
                        "pages_checked": 0,
                        "pdfs_checked": 0,
                        "errors": [],
                        "csv_file": None,
                        "download_url": None,
                    }

                website_results.append(result)

        order = {
            url: index
            for index, url in enumerate(urls)
        }

        website_results.sort(
            key=lambda item: order.get(item["url"], 999999)
        )

        # Save results in original input order.
        for result in website_results:

            url = result["url"]
            records = result["records"]
            location_data = result.get("location")

            if result["status"] == "success":
                successful_count += 1

            elif result["status"] == "failed":
                failed_count += 1

            for record in records:
                if isinstance(record, dict):
                    record["Website"] = url

            all_records.extend(records)

            if records or location_data:
                changes = save_pricing_records(
                    run_id,
                    url,
                    records,
                    location_data,
                )

                all_changes.extend(changes)

            if records:
                csv_filename = create_csv_report(
                    records,
                    url,
                    run_id,
                )

                result["csv_file"] = csv_filename
                result["download_url"] = (
                    f"/download/{csv_filename}"
                )

            all_quality_issues.extend(
                check_data_quality(records)
            )

        complete_scrape_run(
            run_id,
            successful_count,
            failed_count,
            len(all_records),
        )

        excel_filename = create_excel_report(
            all_records,
            all_changes,
            all_quality_issues,
            website_results,
            run_id,
        )

        failed_results = [
            result for result in website_results
            if result["status"] == "failed"
        ]

        no_pricing_results = [
            result for result in website_results
            if result["status"] == "no_pricing"
        ]

        return jsonify({
            "success": True,
            "message": "Scraping run completed.",
            "run_id": run_id,
            "summary": {
                "total_websites": len(urls),
                "successful_websites": successful_count,
                "failed_websites": failed_count,
                "no_pricing_websites": len(no_pricing_results),
                "total_records": len(all_records),
                "price_changes": len(all_changes),
                "quality_issues": len(all_quality_issues),
            },
            "website_results": website_results,
            "failed_results": failed_results,
            "no_pricing_results": no_pricing_results,
            "price_changes": all_changes,
            "quality_issues": all_quality_issues,
            "excel_file": excel_filename,
            "excel_download_url": (
                f"/download-excel/{excel_filename}"
            ),
        })

    except Exception as error:
        app.logger.exception(
            "Scraping run %s failed during processing",
            run_id,
        )

        try:
            complete_scrape_run(
                run_id,
                successful_count,
                max(failed_count, len(urls) - successful_count),
                len(all_records),
            )
        except Exception:
            app.logger.exception(
                "Could not update failed scrape run %s",
                run_id,
            )

        return jsonify({
            "success": False,
            "message": "Scraping run encountered a processing error.",
            "run_id": run_id,
            "error": str(error),
            "summary": {
                "total_websites": len(urls),
                "successful_websites": successful_count,
                "failed_websites": max(
                    failed_count,
                    len(urls) - successful_count,
                ),
                "total_records": len(all_records),
            },
        }), 500


# ============================================================
# DASHBOARD API
# ============================================================

@app.route("/api/dashboard", methods=["GET"])
def api_dashboard():

    with get_db_connection() as connection:

        total_centers = connection.execute(
            "SELECT COUNT(*) FROM centers"
        ).fetchone()[0]

        total_records = connection.execute(
            "SELECT COUNT(*) FROM pricing_records"
        ).fetchone()[0]

        total_runs = connection.execute(
            "SELECT COUNT(*) FROM scrape_runs"
        ).fetchone()[0]

        total_changes = connection.execute(
            "SELECT COUNT(*) FROM price_changes"
        ).fetchone()[0]

        increase_count = connection.execute(
            """
            SELECT COUNT(*) FROM price_changes
            WHERE change_type = 'Increased'
            """
        ).fetchone()[0]

        decrease_count = connection.execute(
            """
            SELECT COUNT(*) FROM price_changes
            WHERE change_type = 'Decreased'
            """
        ).fetchone()[0]

        range_change_count = connection.execute(
            """
            SELECT COUNT(*) FROM price_changes
            WHERE change_type = 'Range Changed'
            """
        ).fetchone()[0]

        latest_change = connection.execute(
            """
            SELECT detected_at
            FROM price_changes
            ORDER BY id DESC
            LIMIT 1
            """
        ).fetchone()

        state_rows = connection.execute(
            """
            SELECT state, COUNT(*) AS center_count
            FROM centers
            WHERE state IS NOT NULL AND state != ''
            GROUP BY state
            ORDER BY center_count DESC
            """
        ).fetchall()

        modality_rows = connection.execute(
            """
            SELECT modality, COUNT(*) AS record_count
            FROM pricing_records
            WHERE modality IS NOT NULL AND modality != ''
            GROUP BY modality
            ORDER BY record_count DESC
            """
        ).fetchall()

        latest_runs = connection.execute(
            """
            SELECT *
            FROM scrape_runs
            ORDER BY id DESC
            LIMIT 10
            """
        ).fetchall()

    return jsonify({
        "success": True,
        "summary": {
            "total_centers": total_centers,
            "total_records": total_records,
            "total_runs": total_runs,
            "total_price_changes": total_changes,
            "price_increases": increase_count,
            "price_decreases": decrease_count,
            "range_changes": range_change_count,
            "latest_detected_at": (
                latest_change["detected_at"]
                if latest_change else None
            ),
        },
        "centers_by_state": [
            dict(row) for row in state_rows
        ],
        "records_by_modality": [
            dict(row) for row in modality_rows
        ],
        "recent_runs": [
            dict(row) for row in latest_runs
        ],
    })


# ============================================================
# PRICE HISTORY API
# ============================================================

@app.route("/api/history", methods=["GET"])
def api_history():

    limit = request.args.get("limit", 500, type=int)
    limit = max(1, min(limit, 5000))

    center_id = request.args.get("center_id", type=int)
    service = request.args.get("service", "").strip()
    start_date = request.args.get("start_date", "").strip()
    end_date = request.args.get("end_date", "").strip()

    query = """
        SELECT
            p.*,
            c.website_url,
            c.center_name,
            c.city,
            c.state
        FROM pricing_records p
        JOIN centers c ON c.id = p.center_id
        WHERE 1 = 1
    """

    params = []

    if center_id:
        query += " AND p.center_id = ?"
        params.append(center_id)

    if service:
        query += " AND p.service LIKE ?"
        params.append(f"%{service}%")

    if start_date:
        query += " AND p.fetched_at >= ?"
        params.append(start_date)

    if end_date:
        query += " AND p.fetched_at <= ?"
        params.append(end_date)

    query += " ORDER BY p.id DESC LIMIT ?"
    params.append(limit)

    with get_db_connection() as connection:
        rows = connection.execute(
            query,
            params,
        ).fetchall()

    return jsonify({
        "success": True,
        "records": [
            dict(row) for row in rows
        ],
    })


# ============================================================
# PRICE CHANGES API
# ============================================================

@app.route("/api/price-changes", methods=["GET"])
def api_price_changes():

    limit = request.args.get("limit", 500, type=int)
    limit = max(1, min(limit, 5000))

    center_id = request.args.get("center_id", type=int)
    service = request.args.get("service", "").strip()
    change_type = request.args.get("change_type", "").strip()

    query = """
        SELECT
            pc.*,
            c.website_url,
            c.center_name,
            c.city,
            c.state
        FROM price_changes pc
        JOIN centers c ON c.id = pc.center_id
        WHERE COALESCE(pc.verification_status, 'legacy_unverified') != 'legacy_unverified'
    """

    params = []

    if center_id:
        query += " AND pc.center_id = ?"
        params.append(center_id)

    if service:
        query += " AND pc.service LIKE ?"
        params.append(f"%{service}%")

    if change_type:
        query += " AND pc.change_type = ?"
        params.append(change_type)

    query += " ORDER BY pc.id DESC LIMIT ?"
    params.append(limit)

    with get_db_connection() as connection:
        rows = connection.execute(
            query,
            params,
        ).fetchall()

    return jsonify({
        "success": True,
        "changes": [
            dict(row) for row in rows
        ],
    })


# ============================================================
# LOCATION API
# ============================================================

@app.route("/api/locations", methods=["GET"])
def api_locations():

    with get_db_connection() as connection:
        rows = connection.execute(
            """
            SELECT *
            FROM centers
            ORDER BY state, city, center_name
            """
        ).fetchall()

    return jsonify({
        "success": True,
        "locations": [
            dict(row) for row in rows
        ],
    })


# ============================================================
# ANALYTICS API
# ============================================================

@app.route("/api/analytics", methods=["GET"])
def api_analytics():

    with get_db_connection() as connection:

        modality_rows = connection.execute(
            """
            SELECT
                modality,
                COUNT(*) AS record_count,
                AVG((min_price + max_price) / 2.0) AS average_price,
                MIN(min_price) AS lowest_price,
                MAX(max_price) AS highest_price
            FROM pricing_records
            WHERE min_price IS NOT NULL
            GROUP BY modality
            ORDER BY record_count DESC
            """
        ).fetchall()

        state_rows = connection.execute(
            """
            SELECT
                state,
                COUNT(*) AS center_count
            FROM centers
            WHERE state IS NOT NULL AND state != ''
            GROUP BY state
            ORDER BY center_count DESC
            """
        ).fetchall()

        trend_rows = connection.execute(
            """
            SELECT
                date(detected_at) AS detected_date,
                change_type,
                COUNT(*) AS change_count
            FROM price_changes
            WHERE detected_at IS NOT NULL
            GROUP BY date(detected_at), change_type
            ORDER BY detected_date
            """
        ).fetchall()

    return jsonify({
        "success": True,
        "by_modality": [
            dict(row) for row in modality_rows
        ],
        "by_state": [
            dict(row) for row in state_rows
        ],
        "price_change_trend": [
            dict(row) for row in trend_rows
        ],
    })


# ============================================================
# DATA QUALITY API
# ============================================================

@app.route("/api/data-quality", methods=["GET"])
def api_data_quality():

    with get_db_connection() as connection:
        rows = connection.execute(
            """
            SELECT
                service AS Service,
                price AS Price,
                min_price AS 'Min Price',
                max_price AS 'Max Price',
                modality AS Modality,
                source_url AS Source
            FROM pricing_records
            ORDER BY id DESC
            LIMIT 5000
            """
        ).fetchall()

    issues = check_data_quality([
        dict(row) for row in rows
    ])

    return jsonify({
        "success": True,
        "checked_records": len(rows),
        "issue_count": len(issues),
        "issues": issues,
    })


# ============================================================
# AUTOMATIC MONITORING WORKER
# ============================================================

def update_monitoring_status(
    center_id,
    status,
    error_message=None,
):

    now = datetime.now(timezone.utc)

    with get_db_connection() as connection:

        row = connection.execute(
            """
            SELECT interval_minutes
            FROM monitoring
            WHERE center_id = ?
            """,
            (center_id,),
        ).fetchone()

        if not row:
            return

        interval = max(5, int(row["interval_minutes"] or 60))

        next_check = (
            now + timedelta(minutes=interval)
        ).isoformat(timespec="seconds")

        connection.execute(
            """
            UPDATE monitoring
            SET
                last_checked_at = ?,
                next_check_at = ?,
                last_status = ?,
                last_error = ?
            WHERE center_id = ?
            """,
            (
                now.isoformat(timespec="seconds"),
                next_check,
                status,
                error_message,
                center_id,
            ),
        )


def run_scheduled_center_check(center_id, website_url):

    run_id = None

    try:
        run_id = create_scrape_run(1)

        result = scrape_one_website(website_url)

        records = result.get("records", [])
        location_data = result.get("location")

        if result["status"] == "failed":

            complete_scrape_run(run_id, 0, 1, 0)

            update_monitoring_status(
                center_id,
                "Failed",
                result.get("message"),
            )

            return

        if records or location_data:
            save_pricing_records(
                run_id,
                website_url,
                records,
                location_data,
            )

        complete_scrape_run(
            run_id,
            1 if records else 0,
            0,
            len(records),
        )

        if records:
            update_monitoring_status(
                center_id,
                "Success",
                None,
            )
        else:
            update_monitoring_status(
                center_id,
                "No pricing data",
                None,
            )

    except Exception as error:

        if run_id is not None:
            try:
                complete_scrape_run(run_id, 0, 1, 0)
            except Exception:
                app.logger.exception(
                    "Could not complete monitoring scrape run"
                )

        update_monitoring_status(
            center_id,
            "Failed",
            str(error),
        )

        app.logger.exception(
            "Scheduled check failed for %s",
            website_url,
        )

    finally:
        with MONITOR_LOCK:
            MONITOR_IN_FLIGHT.discard(center_id)


def monitoring_scheduler():
    """Dispatch due centers to the monitoring worker pool."""

    while True:
        try:
            now = utc_now()

            with get_db_connection() as connection:
                due_centers = connection.execute(
                    """
                    SELECT
                        m.center_id,
                        m.interval_minutes,
                        c.website_url
                    FROM monitoring m
                    JOIN centers c ON c.id = m.center_id
                    WHERE
                        m.enabled = 1
                        AND (
                            m.next_check_at IS NULL
                            OR m.next_check_at <= ?
                        )
                    ORDER BY m.next_check_at
                    LIMIT 50
                    """,
                    (now,),
                ).fetchall()

            for row in due_centers:

                center_id = row["center_id"]

                with MONITOR_LOCK:
                    if center_id in MONITOR_IN_FLIGHT:
                        continue

                    MONITOR_IN_FLIGHT.add(center_id)

                try:
                    interval = max(
                        5,
                        int(row["interval_minutes"] or 60),
                    )

                    next_check = (
                        datetime.now(timezone.utc)
                        + timedelta(minutes=interval)
                    ).isoformat(timespec="seconds")

                    with get_db_connection() as connection:
                        connection.execute(
                            """
                            UPDATE monitoring
                            SET next_check_at = ?
                            WHERE center_id = ?
                            """,
                            (next_check, center_id),
                        )

                    MONITOR_EXECUTOR.submit(
                        run_scheduled_center_check,
                        center_id,
                        row["website_url"],
                    )

                except Exception:

                    with MONITOR_LOCK:
                        MONITOR_IN_FLIGHT.discard(center_id)

                    app.logger.exception(
                        "Could not dispatch monitoring job for %s",
                        center_id,
                    )

        except Exception:
            app.logger.exception(
                "Monitoring scheduler encountered an error"
            )

        threading.Event().wait(SCHEDULER_CHECK_SECONDS)


def start_monitoring_scheduler():

    global SCHEDULER_STARTED

    if SCHEDULER_STARTED:
        return

    SCHEDULER_STARTED = True

    thread = threading.Thread(
        target=monitoring_scheduler,
        daemon=True,
        name="pricing-monitor-scheduler",
    )

    thread.start()


# ============================================================
# MONITORING API
# ============================================================

@app.route("/api/monitoring", methods=["GET"])
def api_monitoring():

    with get_db_connection() as connection:
        rows = connection.execute(
            """
            SELECT
                m.center_id,
                m.enabled,
                m.interval_minutes,
                m.next_check_at,
                m.last_checked_at,
                m.last_status,
                m.last_error,
                c.website_url,
                c.center_name,
                c.address,
                c.city,
                c.state
            FROM monitoring m
            JOIN centers c ON c.id = m.center_id
            ORDER BY c.center_name
            """
        ).fetchall()

    return jsonify({
        "success": True,
        "monitoring": [
            dict(row) for row in rows
        ],
        "worker_started": SCHEDULER_STARTED,
        "interval_minutes": MONITOR_INTERVAL_MINUTES,
    })


@app.route(
    "/api/monitoring/<int:center_id>",
    methods=["POST"],
)
def api_update_monitoring(center_id):

    data = request.get_json(silent=True) or {}

    enabled = data.get("enabled")

    if not isinstance(enabled, bool):
        return jsonify({
            "success": False,
            "error": "The enabled field must be true or false.",
        }), 400

    interval = data.get(
        "interval_minutes",
        MONITOR_INTERVAL_MINUTES,
    )

    try:
        interval = int(interval)
    except (ValueError, TypeError):
        return jsonify({
            "success": False,
            "error": "Invalid monitoring interval.",
        }), 400

    if interval < 5 or interval > 10080:
        return jsonify({
            "success": False,
            "error": "Interval must be between 5 and 10080 minutes.",
        }), 400

    with get_db_connection() as connection:

        center = connection.execute(
            "SELECT id FROM centers WHERE id = ?",
            (center_id,),
        ).fetchone()

        if not center:
            return jsonify({
                "success": False,
                "error": "Center not found.",
            }), 404

        next_check = (
            datetime.now(timezone.utc)
            + timedelta(minutes=interval)
        ).isoformat(timespec="seconds")

        connection.execute(
            """
            INSERT INTO monitoring (
                center_id,
                enabled,
                interval_minutes,
                next_check_at,
                last_status
            )
            VALUES (?, ?, ?, ?, 'Pending')
            ON CONFLICT(center_id)
            DO UPDATE SET
                enabled = excluded.enabled,
                interval_minutes = excluded.interval_minutes,
                next_check_at = excluded.next_check_at
            """,
            (
                center_id,
                1 if enabled else 0,
                interval,
                next_check,
            ),
        )

    return jsonify({
        "success": True,
        "message": (
            "Monitoring enabled."
            if enabled else "Monitoring paused."
        ),
        "center_id": center_id,
        "enabled": enabled,
        "interval_minutes": interval,
    })


# ============================================================
# DOWNLOAD ROUTES
# ============================================================

@app.route("/download/<filename>")
def download_csv(filename):

    safe_name = secure_filename(filename)

    if not safe_name or safe_name != filename:
        return jsonify({
            "success": False,
            "error": "Invalid filename.",
        }), 400

    return send_from_directory(
        OUTPUT_DIR,
        safe_name,
        as_attachment=True,
    )


@app.route("/download-excel/<filename>")
def download_excel(filename):

    safe_name = secure_filename(filename)

    if not safe_name or safe_name != filename:
        return jsonify({
            "success": False,
            "error": "Invalid filename.",
        }), 400

    return send_from_directory(
        OUTPUT_DIR,
        safe_name,
        as_attachment=True,
    )


# ============================================================
# HEALTH CHECK
# ============================================================

@app.route("/health", methods=["GET"])
def health():

    with get_db_connection() as connection:

        database_status = connection.execute(
            "SELECT 1"
        ).fetchone()

        monitored_centers = connection.execute(
            """
            SELECT COUNT(*)
            FROM monitoring
            WHERE enabled = 1
            """
        ).fetchone()[0]

    return jsonify({
        "status": "running",
        "project": "Medical Pricing Intelligence Dashboard",
        "database": (
            "connected" if database_status else "unavailable"
        ),
        "database_path": DATABASE_PATH,
        "max_files": MAX_FILES,
        "max_websites": MAX_WEBSITES,
        "max_workers": MAX_WORKERS,
        "monitoring_enabled": SCHEDULER_STARTED,
        "monitored_centers": monitored_centers,
    })


# ============================================================
# MAIN PAGE
# ============================================================

@app.route("/")
def index():
    return render_template("index.html")


# ============================================================
# ERROR HANDLERS
# ============================================================

@app.errorhandler(413)
def file_too_large(error):

    return jsonify({
        "success": False,
        "error": "Uploaded files exceed the 50 MB limit.",
    }), 413


@app.errorhandler(404)
def not_found(error):

    return jsonify({
        "success": False,
        "error": "Requested resource was not found.",
    }), 404


@app.errorhandler(500)
def internal_error(error):

    app.logger.exception("Internal server error")

    return jsonify({
        "success": False,
        "error": "An internal server error occurred.",
    }), 500


# ============================================================
# START APPLICATION
# ============================================================

if __name__ == "__main__":

    print("=" * 60)
    print("MEDICAL PRICING INTELLIGENCE DASHBOARD")
    print("=" * 60)
    print("Server: http://127.0.0.1:5000")
    print(f"Database: {DATABASE_PATH}")
    print(f"Maximum websites: {MAX_WEBSITES}")
    print(f"Maximum upload files: {MAX_FILES}")
    print(f"Worker threads: {MAX_WORKERS}")
    print(f"Monitoring interval: {MONITOR_INTERVAL_MINUTES} minutes")
    print("=" * 60)

    start_monitoring_scheduler()

    app.run(
        host="127.0.0.1",
        port=5000,
        debug=True,
        use_reloader=False,
        threaded=True,
    )
