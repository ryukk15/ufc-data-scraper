#!/usr/bin/env python3
"""
OCTANT V2 UFC fighter profile detail updater.

This script reads output/ufc_fighter_database.xlsx, visits each UFC.com fighter
profile URL from fighters_all, and fills missing profile details.

It intentionally does not touch the V1 scraper, odds collector, AI pipeline,
frontend, n8n workflow, or run_all.py.
"""

from __future__ import annotations

import html
import re
import shutil
import time
from datetime import datetime
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple
from urllib.parse import urljoin

import requests
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


BASE_URL = "https://www.ufc.com"
SCRIPT_NAME = "ufc_fighter_profile_detail_scraper.py"
PROFILE_REQUEST_DELAY_SECONDS = 1.0
REQUEST_TIMEOUT_SECONDS = 30
REQUEST_RETRIES = 2

# For testing, set this to 10. Use None to scrape every fighter in fighters_all.
MAX_FIGHTERS_TO_SCRAPE = None

# When True, successful rows with core profile fields already filled are skipped.
SKIP_ALREADY_SCRAPED = False

PROJECT_ROOT = Path(__file__).resolve().parents[1]
OUTPUT_DIR = PROJECT_ROOT / "output"
BACKUP_DIR = OUTPUT_DIR / "backups"
FIGHTER_DATABASE_WORKBOOK_PATH = OUTPUT_DIR / "ufc_fighter_database.xlsx"


FIGHTERS_ALL_NEW_COLUMNS = [
    "place_of_birth",
    "trains_at",
    "fighting_style",
    "leg_reach",
    "octagon_debut",
    "profile_last_scraped",
    "profile_scrape_status",
    "profile_scrape_error",
]

PROFILE_DETAILS_COLUMNS = [
    "fighter_id",
    "fighter_name",
    "fighter_slug",
    "fighter_profile_url",
    "nickname",
    "status",
    "country",
    "place_of_birth",
    "trains_at",
    "fighting_style",
    "age",
    "date_of_birth",
    "height",
    "weight",
    "reach",
    "leg_reach",
    "stance",
    "octagon_debut",
    "record",
    "wins",
    "losses",
    "draws",
    "image_url",
    "profile_scrape_status",
    "profile_scrape_error",
    "profile_last_scraped",
    "source_url",
]

SCRAPE_LOG_COLUMNS = [
    "timestamp",
    "script_name",
    "source_url",
    "status",
    "message",
    "fighters_found",
    "ranked_fighters_found",
    "errors_count",
    "fighters_processed",
    "fighters_updated",
    "fighters_skipped",
]

UPDATE_FIELDS_WHEN_PRESENT = [
    "nickname",
    "country",
    "record",
    "wins",
    "losses",
    "draws",
    "height",
    "weight",
    "reach",
    "stance",
    "age",
    "image_url",
    "place_of_birth",
    "trains_at",
    "fighting_style",
    "leg_reach",
    "octagon_debut",
]

LABEL_TO_FIELD = {
    "status": "status",
    "country": "country",
    "place of birth": "place_of_birth",
    "birthplace": "place_of_birth",
    "born": "place_of_birth",
    "trains at": "trains_at",
    "training out of": "trains_at",
    "fighting style": "fighting_style",
    "fighting out of": "trains_at",
    "age": "age",
    "date of birth": "date_of_birth",
    "dob": "date_of_birth",
    "height": "height",
    "weight": "weight",
    "reach": "reach",
    "leg reach": "leg_reach",
    "stance": "stance",
    "octagon debut": "octagon_debut",
}


def log(message: str) -> None:
    print(message, flush=True)


def current_timestamp() -> str:
    return datetime.now().isoformat(timespec="seconds")


def clean_text(value: object) -> str:
    text = html.unescape("" if value is None else str(value))
    text = re.sub(r"<script\b.*?</script>", " ", text, flags=re.IGNORECASE | re.DOTALL)
    text = re.sub(r"<style\b.*?</style>", " ", text, flags=re.IGNORECASE | re.DOTALL)
    text = re.sub(r"<[^>]+>", " ", text)
    text = text.replace("\xa0", " ")
    return re.sub(r"\s+", " ", text).strip()


def normalize_label(value: str) -> str:
    value = clean_text(value).lower()
    value = value.replace(":", "")
    value = re.sub(r"[^a-z0-9 ]+", " ", value)
    return re.sub(r"\s+", " ", value).strip()


def make_absolute_url(url: str) -> str:
    if not url:
        return ""
    return urljoin(BASE_URL, html.unescape(url))


def make_backup() -> Path:
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = BACKUP_DIR / f"ufc_fighter_database_backup_{timestamp}.xlsx"
    shutil.copy2(FIGHTER_DATABASE_WORKBOOK_PATH, backup_path)
    return backup_path


def sheet_to_rows(workbook, sheet_name: str) -> Tuple[List[str], List[Dict[str, object]]]:
    if sheet_name not in workbook.sheetnames:
        return [], []

    worksheet = workbook[sheet_name]
    rows = list(worksheet.iter_rows(values_only=True))
    if not rows:
        return [], []

    columns = [clean_text(value) for value in rows[0]]
    data_rows: List[Dict[str, object]] = []
    for row in rows[1:]:
        record: Dict[str, object] = {}
        for index, column in enumerate(columns):
            record[column] = row[index] if index < len(row) and row[index] is not None else ""
        data_rows.append(record)

    return columns, data_rows


def ensure_columns(columns: List[str], new_columns: Iterable[str]) -> List[str]:
    updated = list(columns)
    for column in new_columns:
        if column not in updated:
            updated.append(column)
    return updated


def clear_and_write_sheet(workbook, sheet_name: str, rows: List[Dict[str, object]], columns: List[str]) -> None:
    if sheet_name in workbook.sheetnames:
        worksheet = workbook[sheet_name]
        worksheet.delete_rows(1, worksheet.max_row)
    else:
        worksheet = workbook.create_sheet(sheet_name)

    worksheet.append(columns)
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAF7")
    for cell in worksheet[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill

    for row in rows:
        worksheet.append([row.get(column, "") for column in columns])

    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    autosize_columns(worksheet)


def autosize_columns(worksheet) -> None:
    for column_cells in worksheet.columns:
        max_length = 0
        column_letter = get_column_letter(column_cells[0].column)
        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            max_length = max(max_length, len(value))
        worksheet.column_dimensions[column_letter].width = min(max(max_length + 2, 12), 60)


def fetch_profile_page(session: requests.Session, url: str) -> Tuple[Optional[str], str]:
    last_error = ""
    for attempt in range(1, REQUEST_RETRIES + 2):
        try:
            response = session.get(url, timeout=REQUEST_TIMEOUT_SECONDS)
            response.raise_for_status()
            time.sleep(PROFILE_REQUEST_DELAY_SECONDS)
            return response.text, ""
        except requests.RequestException as exc:
            last_error = str(exc)
            if attempt <= REQUEST_RETRIES:
                time.sleep(PROFILE_REQUEST_DELAY_SECONDS * attempt)

    return None, last_error


def extract_first_match(page_html: str, patterns: Iterable[str]) -> str:
    for pattern in patterns:
        match = re.search(pattern, page_html, flags=re.IGNORECASE | re.DOTALL)
        if match:
            return clean_text(match.group(1))
    return ""


def extract_image_url(page_html: str) -> str:
    patterns = [
        r'<meta\s+property=["\']og:image["\']\s+content=["\']([^"\']+)["\']',
        r'<meta\s+content=["\']([^"\']+)["\']\s+property=["\']og:image["\']',
        r'<img[^>]+class=["\'][^"\']*(?:hero-profile|athlete|profile)[^"\']*["\'][^>]+src=["\']([^"\']+)["\']',
        r'<img[^>]+src=["\']([^"\']+)["\'][^>]+class=["\'][^"\']*(?:hero-profile|athlete|profile)[^"\']*["\']',
    ]
    url = extract_first_match(page_html, patterns)
    return make_absolute_url(url)


def extract_labeled_fields(page_html: str) -> Dict[str, str]:
    fields: Dict[str, str] = {}
    label_value_patterns = [
        r'<div[^>]*class=["\'][^"\']*c-bio__label[^"\']*["\'][^>]*>(.*?)</div>\s*<div[^>]*class=["\'][^"\']*c-bio__text[^"\']*["\'][^>]*>(.*?)</div>',
        r'<div[^>]*class=["\'][^"\']*(?:field__label|views-label|label)[^"\']*["\'][^>]*>(.*?)</div>\s*<div[^>]*class=["\'][^"\']*(?:field__item|field__value|text|value)[^"\']*["\'][^>]*>(.*?)</div>',
        r'<dt[^>]*>(.*?)</dt>\s*<dd[^>]*>(.*?)</dd>',
    ]

    for pattern in label_value_patterns:
        for raw_label, raw_value in re.findall(pattern, page_html, flags=re.IGNORECASE | re.DOTALL):
            label = normalize_label(raw_label)
            field_name = LABEL_TO_FIELD.get(label)
            value = clean_text(raw_value)
            if field_name and value and not fields.get(field_name):
                fields[field_name] = value

    text = clean_text(page_html)
    for label, field_name in LABEL_TO_FIELD.items():
        if fields.get(field_name):
            continue
        display_label = re.escape(label)
        match = re.search(
            rf"\b{display_label}\b\s+([^|]+?)(?=\s+(?:status|country|place of birth|trains at|fighting style|age|date of birth|height|weight|reach|leg reach|stance|octagon debut)\b|$)",
            text,
            flags=re.IGNORECASE,
        )
        if match:
            fields[field_name] = clean_text(match.group(1))

    return fields


def extract_record(page_html: str) -> Tuple[str, str, str, str]:
    text = clean_text(page_html)
    patterns = [
        r"(\d+)\s*-\s*(\d+)\s*-\s*(\d+)\s*\(\s*W\s*-\s*L\s*-\s*D\s*\)",
        r"Record\s+(\d+)\s*-\s*(\d+)\s*-\s*(\d+)",
        r"\b(\d{1,2})\s*-\s*(\d{1,2})\s*-\s*(\d{1,2})\b",
    ]

    for pattern in patterns:
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if match:
            wins, losses, draws = match.groups()
            return f"{wins}-{losses}-{draws} (W-L-D)", wins, losses, draws

    return "", "", "", ""


def format_height_as_feet_inches(value: object) -> str:
    text = clean_text(value)
    if not text:
        return ""

    if re.search(r"\d+\s*(?:'|ft|feet)", text, flags=re.IGNORECASE):
        return text

    number_match = re.search(r"\d+(?:\.\d+)?", text)
    if not number_match:
        return text

    inches = float(number_match.group(0))
    if inches <= 0:
        return text

    total_inches = int(round(inches))
    feet = total_inches // 12
    remaining_inches = total_inches % 12
    return f"{feet}' {remaining_inches}\""


def parse_profile_details(page_html: str, fighter: Dict[str, object], timestamp: str) -> Dict[str, object]:
    details: Dict[str, object] = {
        "fighter_id": fighter.get("fighter_id", ""),
        "fighter_name": fighter.get("fighter_name", ""),
        "fighter_slug": fighter.get("fighter_slug", ""),
        "fighter_profile_url": fighter.get("fighter_profile_url", ""),
        "profile_scrape_status": "success",
        "profile_scrape_error": "",
        "profile_last_scraped": timestamp,
        "source_url": fighter.get("fighter_profile_url", ""),
        "last_updated": timestamp,
    }

    labeled_fields = extract_labeled_fields(page_html)
    details.update(labeled_fields)
    if details.get("height"):
        details["height"] = format_height_as_feet_inches(details["height"])

    nickname = extract_first_match(
        page_html,
        [
            r'<p[^>]*class=["\'][^"\']*hero-profile__nickname[^"\']*["\'][^>]*>(.*?)</p>',
            r'<div[^>]*class=["\'][^"\']*nickname[^"\']*["\'][^>]*>(.*?)</div>',
        ],
    )
    if nickname:
        details["nickname"] = nickname

    image_url = extract_image_url(page_html)
    if image_url:
        details["image_url"] = image_url

    record, wins, losses, draws = extract_record(page_html)
    if record:
        details["record"] = record
        details["wins"] = wins
        details["losses"] = losses
        details["draws"] = draws

    return details


def should_skip_fighter(fighter: Dict[str, object]) -> bool:
    if not SKIP_ALREADY_SCRAPED:
        return False
    if str(fighter.get("profile_scrape_status", "")).lower() != "success":
        return False

    required_fields = ["age", "height", "reach", "stance"]
    return all(str(fighter.get(field, "")).strip() for field in required_fields)


def merge_profile_details(fighter: Dict[str, object], details: Dict[str, object]) -> bool:
    changed = False

    for field in UPDATE_FIELDS_WHEN_PRESENT:
        value = details.get(field, "")
        if value and str(value).strip() and fighter.get(field) != value:
            fighter[field] = value
            changed = True

    for field in ["profile_last_scraped", "profile_scrape_status", "profile_scrape_error", "last_updated"]:
        value = details.get(field, "")
        if fighter.get(field) != value:
            fighter[field] = value
            changed = True

    return changed


def rank_sort_value(rank_label: object) -> int:
    label = str(rank_label or "").strip().lower()
    if label == "champion":
        return 0
    if label.isdigit():
        return int(label)
    return 999


def bool_sort_value(value: object) -> bool:
    if isinstance(value, bool):
        return value
    return str(value).strip().lower() in {"true", "1", "yes"}


def sort_fighters_by_division(fighters: List[Dict[str, object]]) -> List[Dict[str, object]]:
    return sorted(
        fighters,
        key=lambda row: (
            str(row.get("division") or "zzzz").lower(),
            not bool_sort_value(row.get("is_champion")),
            not bool_sort_value(row.get("is_ranked")),
            rank_sort_value(row.get("rank_label")),
            str(row.get("fighter_name") or "").lower(),
        ),
    )


def append_scrape_log(
    existing_rows: List[Dict[str, object]],
    source_url: str,
    status: str,
    message: str,
    fighters_processed: int,
    fighters_updated: int,
    fighters_skipped: int,
    errors_count: int,
) -> List[Dict[str, object]]:
    existing_rows.append(
        {
            "timestamp": current_timestamp(),
            "script_name": SCRIPT_NAME,
            "source_url": source_url,
            "status": status,
            "message": message,
            "fighters_found": "",
            "ranked_fighters_found": "",
            "errors_count": errors_count,
            "fighters_processed": fighters_processed,
            "fighters_updated": fighters_updated,
            "fighters_skipped": fighters_skipped,
        }
    )
    return existing_rows


def main() -> None:
    log("[1] Loading fighter database...")
    if not FIGHTER_DATABASE_WORKBOOK_PATH.exists():
        raise FileNotFoundError(f"Missing workbook: {FIGHTER_DATABASE_WORKBOOK_PATH}")

    workbook = load_workbook(FIGHTER_DATABASE_WORKBOOK_PATH)
    fighters_columns, fighters = sheet_to_rows(workbook, "fighters_all")
    if not fighters:
        raise RuntimeError("fighters_all sheet is missing or empty.")

    fighters_columns = ensure_columns(fighters_columns, FIGHTERS_ALL_NEW_COLUMNS)
    log(f"[OK] Loaded {len(fighters)} fighters.")

    profile_details_by_slug: Dict[str, Dict[str, object]] = {}
    _, existing_profile_details = sheet_to_rows(workbook, "fighter_profile_details")
    for row in existing_profile_details:
        key = str(row.get("fighter_slug") or row.get("fighter_profile_url") or "").strip()
        if key:
            profile_details_by_slug[key] = row

    source_urls: List[str] = []
    processed = 0
    updated = 0
    skipped = 0
    errors = 0
    timestamp = current_timestamp()
    session = requests.Session()
    session.headers.update(
        {
            "User-Agent": "OCTANT-V2-FighterProfileDetailScraper/1.0 respectful research scraper",
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        }
    )

    fighters_to_scrape = fighters
    if MAX_FIGHTERS_TO_SCRAPE is not None:
        fighters_to_scrape = fighters[:MAX_FIGHTERS_TO_SCRAPE]

    log("[2] Scraping fighter profile pages...")
    for index, fighter in enumerate(fighters_to_scrape, start=1):
        total = len(fighters_to_scrape)
        fighter_name = str(fighter.get("fighter_name") or "Unknown Fighter")
        profile_url = str(fighter.get("fighter_profile_url") or "").strip()
        slug_key = str(fighter.get("fighter_slug") or profile_url).strip()

        if not profile_url:
            skipped += 1
            fighter["profile_scrape_status"] = "skipped"
            fighter["profile_scrape_error"] = "Missing fighter_profile_url"
            fighter["profile_last_scraped"] = timestamp
            log(f"[{index}/{total}] {fighter_name} — WARN missing profile URL")
            continue

        if should_skip_fighter(fighter):
            skipped += 1
            log(f"[{index}/{total}] {fighter_name} — SKIP already scraped")
            continue

        processed += 1
        source_urls.append(profile_url)
        page_html, fetch_error = fetch_profile_page(session, profile_url)
        if not page_html:
            errors += 1
            error_details = {
                "fighter_id": fighter.get("fighter_id", ""),
                "fighter_name": fighter_name,
                "fighter_slug": fighter.get("fighter_slug", ""),
                "fighter_profile_url": profile_url,
                "profile_scrape_status": "error",
                "profile_scrape_error": fetch_error or "Could not fetch page",
                "profile_last_scraped": timestamp,
                "source_url": profile_url,
            }
            merge_profile_details(fighter, error_details)
            profile_details_by_slug[slug_key] = error_details
            log(f"[{index}/{total}] {fighter_name} — ERROR could not fetch page")
            continue

        try:
            details = parse_profile_details(page_html, fighter, timestamp)
            changed = merge_profile_details(fighter, details)
            profile_details_by_slug[slug_key] = details
            if changed:
                updated += 1
            log(f"[{index}/{total}] {fighter_name} — OK")
        except Exception as exc:  # Keep one profile failure from killing the run.
            errors += 1
            error_details = {
                "fighter_id": fighter.get("fighter_id", ""),
                "fighter_name": fighter_name,
                "fighter_slug": fighter.get("fighter_slug", ""),
                "fighter_profile_url": profile_url,
                "profile_scrape_status": "error",
                "profile_scrape_error": str(exc),
                "profile_last_scraped": timestamp,
                "source_url": profile_url,
            }
            merge_profile_details(fighter, error_details)
            profile_details_by_slug[slug_key] = error_details
            log(f"[{index}/{total}] {fighter_name} — ERROR could not parse page")

    status = "success" if errors == 0 else "partial_success"
    message = "Profile detail scrape complete." if errors == 0 else "Profile detail scrape completed with errors."

    log("[3] Writing updated workbook...")
    backup_path = make_backup()
    _, scrape_log_rows = sheet_to_rows(workbook, "scrape_log")
    scrape_log_columns = ensure_columns(SCRAPE_LOG_COLUMNS, [])
    scrape_log_rows = append_scrape_log(
        scrape_log_rows,
        "; ".join(source_urls[:5]) + ("; ..." if len(source_urls) > 5 else ""),
        status,
        message,
        processed,
        updated,
        skipped,
        errors,
    )

    profile_detail_rows = list(profile_details_by_slug.values())
    profile_detail_rows.sort(key=lambda row: str(row.get("fighter_name") or "").lower())

    clear_and_write_sheet(workbook, "fighters_all", fighters, fighters_columns)
    clear_and_write_sheet(workbook, "fighters_by_division", sort_fighters_by_division(fighters), fighters_columns)
    clear_and_write_sheet(workbook, "fighter_profile_details", profile_detail_rows, PROFILE_DETAILS_COLUMNS)
    clear_and_write_sheet(workbook, "scrape_log", scrape_log_rows, scrape_log_columns)

    workbook.save(FIGHTER_DATABASE_WORKBOOK_PATH)
    log(f"[OK] Backup saved: {backup_path.relative_to(PROJECT_ROOT)}")
    log(f"[OK] Updated {FIGHTER_DATABASE_WORKBOOK_PATH.relative_to(PROJECT_ROOT)}")
    log("")
    log("Summary:")
    log(f"fighters processed: {processed}")
    log(f"fighters updated: {updated}")
    log(f"fighters skipped: {skipped}")
    log(f"errors: {errors}")


if __name__ == "__main__":
    main()
