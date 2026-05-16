#!/usr/bin/env python3
"""
OCTANT V2 ESPN fighter history helper scraper.

UFC.com remains the source of truth for the active roster, rankings, and UFC
profile URLs. This script uses ESPN only as a helper source for cleaner fight
history / recent-form rows.

It intentionally does not touch the V1 scraper, run_all.py, odds collector,
AI analysis runner, n8n workflow, or frontend.
"""

from __future__ import annotations

import html
import csv
import json
import re
import shutil
import time
import unicodedata
from datetime import datetime
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple
from urllib.parse import quote_plus, urljoin

import requests
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


SCRIPT_NAME = "espn_fighter_history_scraper.py"
ESPN_BASE_URL = "https://www.espn.com"
ESPN_REQUEST_DELAY_SECONDS = 1.0
SEARCH_REQUEST_DELAY_SECONDS = 1.5
REQUEST_TIMEOUT_SECONDS = 30
REQUEST_RETRIES = 2

# First test run: 10 fighters. Set to None to process every fighter.
MAX_FIGHTERS_TO_SCRAPE = 10
AUTO_MATCH_ONLY = False
SKIP_ALREADY_MAPPED = True
SKIP_ALREADY_SCRAPED = False

# Example: TEST_FIGHTER_NAMES = ["Arnold Allen"]
TEST_FIGHTER_NAMES: List[str] = []

PROJECT_ROOT = Path(__file__).resolve().parents[1]
OUTPUT_DIR = PROJECT_ROOT / "output"
BACKUP_DIR = OUTPUT_DIR / "backups"
FIGHTER_DATABASE_WORKBOOK_PATH = OUTPUT_DIR / "ufc_fighter_database.xlsx"
MANUAL_REVIEW_MD_PATH = OUTPUT_DIR / "espn_manual_mapping_review.md"
MANUAL_REVIEW_CSV_PATH = OUTPUT_DIR / "espn_manual_mapping_review.csv"


FIGHTERS_ALL_ESPN_COLUMNS = [
    "espn_fighter_id",
    "espn_slug",
    "espn_profile_url",
    "espn_mapping_status",
    "espn_mapping_error",
    "espn_last_scraped",
    "espn_last_5_results",
    "espn_last_5_methods",
    "espn_last_5_summary",
    "espn_last_5_source",
    "espn_history_last_updated",
]

ESPN_MAPPING_COLUMNS = [
    "fighter_id",
    "fighter_name",
    "fighter_slug",
    "ufc_profile_url",
    "espn_fighter_id",
    "espn_slug",
    "espn_profile_url",
    "mapping_status",
    "mapping_confidence",
    "mapping_notes",
    "mapping_source",
    "last_updated",
]

ESPN_FIGHT_HISTORY_COLUMNS = [
    "fighter_id",
    "fighter_name",
    "fighter_slug",
    "espn_fighter_id",
    "espn_profile_url",
    "fight_date",
    "opponent_name",
    "result",
    "method",
    "method_group",
    "round",
    "time",
    "event_name",
    "source_url",
    "history_source",
    "history_scrape_status",
    "history_scrape_error",
    "history_last_scraped",
]

ESPN_OUTCOME_COLUMNS = [
    "espn_total_recorded_fights",
    "espn_wins_total",
    "espn_losses_total",
    "espn_draws_total",
    "espn_nc_total",
    "espn_ko_tko_wins",
    "espn_sub_wins",
    "espn_dec_wins",
    "espn_other_wins",
    "espn_ko_tko_losses",
    "espn_sub_losses",
    "espn_dec_losses",
    "espn_other_losses",
    "espn_ko_tko_win_fraction",
    "espn_sub_win_fraction",
    "espn_dec_win_fraction",
    "espn_ko_tko_win_pct",
    "espn_sub_win_pct",
    "espn_dec_win_pct",
    "espn_outcome_method_source",
    "espn_last_5_results",
    "espn_last_5_methods",
    "espn_last_5_summary",
    "espn_last_5_source",
    "espn_history_last_updated",
]

SCRAPE_LOG_NEW_COLUMNS = [
    "timestamp",
    "script_name",
    "source_url",
    "status",
    "message",
    "fighters_processed",
    "fighters_updated",
    "fighters_skipped",
    "espn_profiles_matched",
    "espn_manual_required",
    "fight_rows_collected",
    "errors_count",
]

DATE_FORMATS = [
    "%d %b, %Y",
    "%d %B, %Y",
    "%b %d, %Y",
    "%b. %d, %Y",
    "%B %d, %Y",
    "%m/%d/%Y",
    "%Y-%m-%d",
]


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


def normalize_name(value: object) -> str:
    text = unicodedata.normalize("NFKD", clean_text(value))
    text = "".join(char for char in text if not unicodedata.combining(char))
    text = text.lower()
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def normalize_key(value: object) -> str:
    text = normalize_name(value)
    return text.replace(" ", "_")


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


def make_backup() -> Path:
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = BACKUP_DIR / f"ufc_fighter_database_backup_espn_auto_manual_review_{timestamp}.xlsx"
    shutil.copy2(FIGHTER_DATABASE_WORKBOOK_PATH, backup_path)
    return backup_path


def fetch_url(session: requests.Session, url: str, delay_seconds: float = ESPN_REQUEST_DELAY_SECONDS) -> Tuple[Optional[str], str]:
    last_error = ""
    for attempt in range(1, REQUEST_RETRIES + 2):
        try:
            response = session.get(url, timeout=REQUEST_TIMEOUT_SECONDS)
            response.raise_for_status()
            time.sleep(delay_seconds)
            return response.text, ""
        except requests.RequestException as exc:
            last_error = str(exc)
            if attempt <= REQUEST_RETRIES:
                time.sleep(delay_seconds * attempt)
    return None, last_error


def fetch_json(session: requests.Session, url: str, delay_seconds: float = ESPN_REQUEST_DELAY_SECONDS) -> Tuple[Optional[object], str]:
    text, error = fetch_url(session, url, delay_seconds=delay_seconds)
    if not text:
        return None, error
    try:
        return json.loads(text), ""
    except json.JSONDecodeError as exc:
        return None, str(exc)


def espn_profile_parts(url: object) -> Tuple[str, str, str]:
    text = clean_text(url)
    match = re.search(r"/mma/fighter/_/id/(\d+)/([^/?#]+)", text)
    if not match:
        return "", "", ""
    fighter_id, slug = match.groups()
    canonical = f"https://www.espn.com/mma/fighter/_/id/{fighter_id}/{slug}"
    return fighter_id, slug, canonical


def mapping_key(row: Dict[str, object]) -> str:
    return str(row.get("fighter_id") or row.get("fighter_slug") or "").strip()


def make_mapping_row(
    fighter: Dict[str, object],
    espn_url: str,
    status: str,
    confidence: str,
    notes: str,
    source: str,
    timestamp: str,
) -> Dict[str, object]:
    espn_id, espn_slug, canonical_url = espn_profile_parts(espn_url)
    return {
        "fighter_id": fighter.get("fighter_id", ""),
        "fighter_name": fighter.get("fighter_name", ""),
        "fighter_slug": fighter.get("fighter_slug", ""),
        "ufc_profile_url": fighter.get("fighter_profile_url", ""),
        "espn_fighter_id": espn_id,
        "espn_slug": espn_slug,
        "espn_profile_url": canonical_url or espn_url,
        "mapping_status": status,
        "mapping_confidence": confidence,
        "mapping_notes": notes,
        "mapping_source": source,
        "last_updated": timestamp,
    }


def walk_json(value: object) -> Iterable[object]:
    yield value
    if isinstance(value, dict):
        for child in value.values():
            yield from walk_json(child)
    elif isinstance(value, list):
        for child in value:
            yield from walk_json(child)


def collect_espn_fighter_urls_from_json(value: object) -> List[str]:
    urls: List[str] = []
    for item in walk_json(value):
        if isinstance(item, str) and "/mma/fighter/_/id/" in item:
            urls.append(item)
        elif isinstance(item, dict):
            for key in ["href", "url", "link", "webUrl"]:
                if key in item and "/mma/fighter/_/id/" in str(item[key]):
                    urls.append(str(item[key]))
    return urls


def collect_espn_fighter_urls_from_html(page_html: str) -> List[str]:
    urls = re.findall(r'https?://[^"\']+/mma/fighter/_/id/\d+/[^"\'<\s]+', page_html)
    urls.extend(re.findall(r'/(?:mma)/fighter/_/id/\d+/[^"\'<\s]+', page_html))
    return [urljoin(ESPN_BASE_URL, url) for url in urls]


def candidate_matches_fighter(url: str, fighter_name: str) -> bool:
    _, slug, _ = espn_profile_parts(url)
    return bool(slug) and normalize_name(slug) == normalize_name(fighter_name)


def name_similarity(first: str, second: str) -> float:
    first_parts = normalize_name(first).split()
    second_parts = normalize_name(second).split()
    if not first_parts or not second_parts:
        return 0

    first_set = set(first_parts)
    second_set = set(second_parts)
    overlap = len(first_set & second_set)
    return overlap / max(len(first_set), len(second_set))


def extract_espn_page_fighter_name(page_html: str) -> str:
    patterns = [
        r'<h1[^>]*>(.*?)</h1>',
        r'<meta\s+property=["\']og:title["\']\s+content=["\']([^"\']+)["\']',
        r'<title[^>]*>(.*?)</title>',
    ]
    for pattern in patterns:
        match = re.search(pattern, page_html, flags=re.IGNORECASE | re.DOTALL)
        if match:
            title = clean_text(match.group(1))
            title = re.sub(r"\s+-\s+.*$", "", title)
            title = re.sub(r"\s+MMA\s+.*$", "", title, flags=re.IGNORECASE)
            if title:
                return title
    return ""


def validate_espn_candidate(session: requests.Session, url: str, fighter_name: str) -> Tuple[bool, str, str]:
    espn_id, espn_slug, canonical_url = espn_profile_parts(url)
    if not espn_id or not canonical_url:
        return False, "low", "URL is not an ESPN MMA fighter profile."

    if candidate_matches_fighter(canonical_url, fighter_name):
        return True, "high", "ESPN URL slug matches UFC fighter name."

    page_html, error = fetch_url(session, canonical_url, delay_seconds=SEARCH_REQUEST_DELAY_SECONDS)
    if not page_html:
        return False, "low", f"Could not validate ESPN candidate page: {error}"

    espn_name = extract_espn_page_fighter_name(page_html)
    similarity = name_similarity(fighter_name, espn_name)
    if similarity >= 1:
        return True, "high", f"ESPN page name validated: {espn_name}"
    if similarity >= 0.67:
        return True, "medium", f"ESPN page name fuzzy match: {espn_name}"
    return False, "low", f"Rejected ESPN candidate name '{espn_name}' for '{fighter_name}'."


def mapping_has_url(mapping: Dict[str, object]) -> bool:
    return bool(str(mapping.get("espn_profile_url") or "").strip())


def mapping_is_manual(mapping: Dict[str, object]) -> bool:
    return str(mapping.get("mapping_source") or "").strip().lower() == "manual"


def mapping_from_existing_url(fighter: Dict[str, object], existing_mapping: Dict[str, object], timestamp: str) -> Dict[str, object]:
    espn_url = str(existing_mapping.get("espn_profile_url") or "").strip()
    source = "manual" if mapping_is_manual(existing_mapping) or str(existing_mapping.get("mapping_status") or "") == "manual_required" else "existing"
    confidence = "medium" if source == "manual" else str(existing_mapping.get("mapping_confidence") or "medium")
    notes = "Used manually provided ESPN profile URL." if source == "manual" else "Used existing ESPN profile URL from mapping sheet."
    return make_mapping_row(fighter, espn_url, "matched", confidence, notes, source, timestamp)


def auto_match_espn_profile(session: requests.Session, fighter: Dict[str, object], timestamp: str) -> Dict[str, object]:
    fighter_name = str(fighter.get("fighter_name") or "")
    existing_url = str(fighter.get("espn_profile_url") or "").strip()
    if existing_url:
        return make_mapping_row(fighter, existing_url, "matched", "existing", "Used espn_profile_url from fighters_all.", "existing", timestamp)

    query = quote_plus(f"{fighter_name} ESPN MMA fighter")
    search_urls = [
        f"https://site.web.api.espn.com/apis/search/v2?query={query}&limit=10",
        f"https://site.api.espn.com/apis/site/v2/search?query={query}&limit=10",
        f"https://www.espn.com/search/_/q/{quote_plus(fighter_name)}",
    ]

    found_urls: List[str] = []
    for search_url in search_urls:
        if "api" in search_url:
            data, _ = fetch_json(session, search_url, delay_seconds=SEARCH_REQUEST_DELAY_SECONDS)
            if data is not None:
                found_urls.extend(collect_espn_fighter_urls_from_json(data))
        else:
            page_html, _ = fetch_url(session, search_url, delay_seconds=SEARCH_REQUEST_DELAY_SECONDS)
            if page_html:
                found_urls.extend(collect_espn_fighter_urls_from_html(page_html))

    seen_urls = []
    for url in found_urls:
        _, _, canonical_url = espn_profile_parts(url)
        if canonical_url and canonical_url not in seen_urls:
            seen_urls.append(canonical_url)

    for url in seen_urls:
        valid, confidence, notes = validate_espn_candidate(session, url, fighter_name)
        if valid and confidence in {"high", "medium"}:
            return make_mapping_row(fighter, url, "matched", confidence, f"Auto-matched. {notes}", "auto", timestamp)

    return make_mapping_row(fighter, "", "manual_required", "low", "Could not confidently auto-match ESPN fighter URL.", "none", timestamp)


def normalize_result(value: object) -> str:
    text = clean_text(value).upper()
    if text in {"W", "WIN"}:
        return "W"
    if text in {"L", "LOSS"}:
        return "L"
    if text in {"D", "DRAW"}:
        return "D"
    if text in {"NC", "NO CONTEST"}:
        return "NC"
    return "UNKNOWN"


def clean_method_label(value: object) -> str:
    text = clean_text(value)
    normalized = text.upper().replace(".", "")
    if normalized in {"U DEC", "UDEC"}:
        return "Decision - Unanimous"
    if normalized in {"S DEC", "SDEC"}:
        return "Decision - Split"
    if normalized in {"M DEC", "MDEC"}:
        return "Decision - Majority"
    if normalized in {"SUB", "SUBMISSION"}:
        return "Submission"
    if "KO" in normalized or "TKO" in normalized:
        return "KO/TKO"
    return text


def normalize_method_group(method: object, result: object) -> str:
    result_text = normalize_result(result)
    method_text = clean_text(method).upper()
    if result_text == "D" or "DRAW" in method_text:
        return "DRAW"
    if result_text == "NC" or "NO CONTEST" in method_text or method_text == "NC":
        return "NC"
    if "DQ" in method_text:
        return "DQ"
    if "SUB" in method_text or "SUBMISSION" in method_text:
        return "SUB"
    if "KO" in method_text or "TKO" in method_text:
        return "KO_TKO"
    if "DEC" in method_text or "DECISION" in method_text:
        return "DEC"
    if not method_text:
        return "UNKNOWN"
    return "OTHER"


def parse_date(value: object) -> Tuple[datetime, str]:
    text = clean_text(value)
    for date_format in DATE_FORMATS:
        try:
            return datetime.strptime(text, date_format), text
        except ValueError:
            continue
    return datetime.min, text


def row_value(row: Dict[str, object], possible_keys: Iterable[str]) -> str:
    normalized_lookup = {normalize_key(key): value for key, value in row.items()}
    for key in possible_keys:
        value = normalized_lookup.get(normalize_key(key))
        if value:
            return clean_text(value)
    return ""


def extract_tables(page_html: str) -> List[List[Dict[str, str]]]:
    table_rows: List[List[Dict[str, str]]] = []
    for table_html in re.findall(r"<table\b.*?</table>", page_html, flags=re.IGNORECASE | re.DOTALL):
        table_text = clean_text(table_html).lower()
        if not all(word in table_text for word in ["date", "opponent"]):
            continue
        if not any(word in table_text for word in ["decision", "res", "rnd", "event"]):
            continue

        header_cells = re.findall(r"<th\b[^>]*>(.*?)</th>", table_html, flags=re.IGNORECASE | re.DOTALL)
        headers = [normalize_key(cell) for cell in header_cells]
        rows: List[Dict[str, str]] = []
        for row_html in re.findall(r"<tr\b[^>]*>(.*?)</tr>", table_html, flags=re.IGNORECASE | re.DOTALL):
            if re.search(r"<th\b", row_html, flags=re.IGNORECASE):
                continue
            cells = re.findall(r"<t[dh]\b[^>]*>(.*?)</t[dh]>", row_html, flags=re.IGNORECASE | re.DOTALL)
            if len(cells) < 4:
                continue
            if headers and len(headers) == len(cells):
                row = {headers[index]: clean_text(cell) for index, cell in enumerate(cells)}
            else:
                row = {f"column_{index}": clean_text(cell) for index, cell in enumerate(cells)}
            if any(row.values()):
                rows.append(row)
        if rows:
            table_rows.append(rows)
    return table_rows


def table_row_to_fight(row: Dict[str, object]) -> Dict[str, str]:
    method = clean_method_label(row_value(row, ["decision", "method", "decision_method", "column_3"]))
    result = normalize_result(row_value(row, ["res", "result", "column_2"]))
    return {
        "fight_date": row_value(row, ["date", "column_0"]),
        "opponent_name": row_value(row, ["opponent", "column_1"]),
        "result": result,
        "method": method,
        "method_group": normalize_method_group(method, result),
        "round": row_value(row, ["rnd", "round", "column_4"]),
        "time": row_value(row, ["time", "column_5"]),
        "event_name": row_value(row, ["event", "event_name", "column_6"]),
    }


def is_valid_fight_row(row: Dict[str, str]) -> bool:
    signals = [
        row.get("fight_date"),
        row.get("opponent_name"),
        row.get("result") if row.get("result") != "UNKNOWN" else "",
        row.get("method"),
        row.get("round"),
        row.get("time"),
        row.get("event_name"),
    ]
    return len([signal for signal in signals if signal]) >= 3 and bool(row.get("opponent_name"))


def dedupe_fights(fights: List[Dict[str, str]]) -> List[Dict[str, str]]:
    seen = set()
    unique: List[Dict[str, str]] = []
    for fight in fights:
        key = (
            fight.get("fight_date", "").lower(),
            fight.get("opponent_name", "").lower(),
            fight.get("result", "").lower(),
            fight.get("method", "").lower(),
            fight.get("round", "").lower(),
            fight.get("time", "").lower(),
            fight.get("event_name", "").lower(),
        )
        if key in seen:
            continue
        seen.add(key)
        unique.append(fight)
    return unique


def sort_fights_newest_first(fights: List[Dict[str, str]]) -> List[Dict[str, str]]:
    if any(parse_date(fight.get("fight_date", ""))[0] != datetime.min for fight in fights):
        return sorted(fights, key=lambda fight: parse_date(fight.get("fight_date", ""))[0], reverse=True)
    return fights


def parse_espn_fight_history(page_html: str) -> List[Dict[str, str]]:
    fights: List[Dict[str, str]] = []
    for table in extract_tables(page_html):
        fights.extend(table_row_to_fight(row) for row in table)
    return sort_fights_newest_first(dedupe_fights([fight for fight in fights if is_valid_fight_row(fight)]))


def build_history_row(fighter: Dict[str, object], mapping: Dict[str, object], fight: Dict[str, str], status: str, error: str, timestamp: str) -> Dict[str, object]:
    return {
        "fighter_id": fighter.get("fighter_id", ""),
        "fighter_name": fighter.get("fighter_name", ""),
        "fighter_slug": fighter.get("fighter_slug", ""),
        "espn_fighter_id": mapping.get("espn_fighter_id", ""),
        "espn_profile_url": mapping.get("espn_profile_url", ""),
        "fight_date": fight.get("fight_date", ""),
        "opponent_name": fight.get("opponent_name", ""),
        "result": normalize_result(fight.get("result", "")),
        "method": clean_method_label(fight.get("method", "")),
        "method_group": normalize_method_group(fight.get("method", ""), fight.get("result", "")),
        "round": fight.get("round", ""),
        "time": fight.get("time", ""),
        "event_name": fight.get("event_name", ""),
        "source_url": mapping.get("espn_profile_url", ""),
        "history_source": "ESPN",
        "history_scrape_status": status,
        "history_scrape_error": error,
        "history_last_scraped": timestamp,
    }


def fraction(numerator: int, denominator: int) -> str:
    return f"{numerator}/{denominator}" if denominator else ""


def pct(numerator: int, denominator: int) -> object:
    return round((numerator / denominator) * 100, 1) if denominator else ""


def count_method(rows: List[Dict[str, object]], method_group: str) -> int:
    return len([row for row in rows if row.get("method_group") == method_group])


def compact_method(method_group: object) -> str:
    text = str(method_group or "")
    return "KO/TKO" if text == "KO_TKO" else text


def build_last_5(history_rows: List[Dict[str, object]]) -> Tuple[str, str, str]:
    last_5 = history_rows[:5]
    results = ",".join(str(row.get("result", "")) for row in last_5)
    methods = ",".join(str(row.get("method_group", "")) for row in last_5)
    summary = ", ".join(
        f"{row.get('result', '')} {row.get('method', '')} vs {row.get('opponent_name', '')}".strip()
        for row in last_5
    )
    return results, methods, summary


def build_espn_outcome_fields(history_rows: List[Dict[str, object]], timestamp: str) -> Dict[str, object]:
    real_rows = [row for row in history_rows if row.get("opponent_name")]
    wins = [row for row in real_rows if row.get("result") == "W"]
    losses = [row for row in real_rows if row.get("result") == "L"]
    draws = [row for row in real_rows if row.get("result") == "D"]
    no_contests = [row for row in real_rows if row.get("result") == "NC"]
    ko_wins = count_method(wins, "KO_TKO")
    sub_wins = count_method(wins, "SUB")
    dec_wins = count_method(wins, "DEC")
    other_wins = len([row for row in wins if row.get("method_group") not in {"KO_TKO", "SUB", "DEC"}])
    ko_losses = count_method(losses, "KO_TKO")
    sub_losses = count_method(losses, "SUB")
    dec_losses = count_method(losses, "DEC")
    other_losses = len([row for row in losses if row.get("method_group") not in {"KO_TKO", "SUB", "DEC"}])
    last_results, last_methods, last_summary = build_last_5(real_rows)
    wins_total = len(wins)
    source = "espn_fight_history" if real_rows else "no_espn_history"
    if real_rows and any(row.get("method_group") in {"UNKNOWN", "OTHER"} for row in real_rows):
        source = "partial_espn_history"
    return {
        "espn_total_recorded_fights": len(real_rows),
        "espn_wins_total": wins_total,
        "espn_losses_total": len(losses),
        "espn_draws_total": len(draws),
        "espn_nc_total": len(no_contests),
        "espn_ko_tko_wins": ko_wins,
        "espn_sub_wins": sub_wins,
        "espn_dec_wins": dec_wins,
        "espn_other_wins": other_wins,
        "espn_ko_tko_losses": ko_losses,
        "espn_sub_losses": sub_losses,
        "espn_dec_losses": dec_losses,
        "espn_other_losses": other_losses,
        "espn_ko_tko_win_fraction": fraction(ko_wins, wins_total),
        "espn_sub_win_fraction": fraction(sub_wins, wins_total),
        "espn_dec_win_fraction": fraction(dec_wins, wins_total),
        "espn_ko_tko_win_pct": pct(ko_wins, wins_total),
        "espn_sub_win_pct": pct(sub_wins, wins_total),
        "espn_dec_win_pct": pct(dec_wins, wins_total),
        "espn_outcome_method_source": source,
        "espn_last_5_results": last_results,
        "espn_last_5_methods": last_methods,
        "espn_last_5_summary": last_summary,
        "espn_last_5_source": "ESPN" if real_rows else "",
        "espn_history_last_updated": timestamp,
    }


def merge_fields(target: Dict[str, object], updates: Dict[str, object], fields: Iterable[str]) -> bool:
    changed = False
    for field in fields:
        value = updates.get(field, "")
        if target.get(field, "") != value:
            target[field] = value
            changed = True
    return changed


def preserve_unscraped_rows(existing_rows: List[Dict[str, object]], refreshed_rows: List[Dict[str, object]], refreshed_ids: Iterable[str]) -> List[Dict[str, object]]:
    refreshed = {str(item) for item in refreshed_ids}
    return [row for row in existing_rows if str(row.get("fighter_id") or "") not in refreshed] + refreshed_rows


def markdown_link(value: object) -> str:
    text = clean_text(value)
    return text.replace("|", "\\|")


def write_manual_review_files(
    manual_rows: List[Dict[str, object]],
    timestamp: str,
    fighters_processed: int,
    auto_matched: int,
    already_mapped: int,
    errors: int,
) -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    lines = [
        "# ESPN Manual Mapping Review",
        "",
        f"Generated: {timestamp}",
        "",
        "## Summary",
        "",
        f"- Fighters processed: {fighters_processed}",
        f"- Auto matched: {auto_matched}",
        f"- Already mapped: {already_mapped}",
        f"- Manual required: {len(manual_rows)}",
        f"- Errors: {errors}",
        "",
        "## Manual Required Fighters",
        "",
        "| Fighter | Division | UFC Profile | Search Suggestion | Mapping Status | ESPN URL To Paste |",
        "|---|---|---|---|---|---|",
    ]

    for row in manual_rows:
        fighter_name = markdown_link(row.get("fighter_name", ""))
        division = markdown_link(row.get("division", ""))
        ufc_url = markdown_link(row.get("ufc_profile_url", ""))
        search = markdown_link(row.get("suggested_search", ""))
        status = markdown_link(row.get("mapping_status", "manual_required"))
        lines.append(f"| {fighter_name} | {division} | {ufc_url} | {search} | {status} |  |")

    lines.extend(
        [
            "",
            "## How To Fix Manual Required Fighters",
            "",
            "1. Search Google or ESPN for: `[fighter name] ESPN MMA fighter`",
            "2. Open the ESPN result that looks like: `https://www.espn.com/mma/fighter/_/id/...`",
            "3. Copy the ESPN URL.",
            "4. Paste it into the `espn_profile_url` column in the `espn_fighter_mapping` sheet.",
            "5. Run: `python3 src/espn_fighter_history_scraper.py`",
            "",
            "Then the script will collect fight history automatically.",
        ]
    )
    MANUAL_REVIEW_MD_PATH.write_text("\n".join(lines) + "\n", encoding="utf-8")

    with MANUAL_REVIEW_CSV_PATH.open("w", newline="", encoding="utf-8") as csv_file:
        writer = csv.DictWriter(
            csv_file,
            fieldnames=[
                "fighter_id",
                "fighter_name",
                "division",
                "ufc_profile_url",
                "suggested_search",
                "espn_profile_url",
            ],
        )
        writer.writeheader()
        for row in manual_rows:
            writer.writerow(
                {
                    "fighter_id": row.get("fighter_id", ""),
                    "fighter_name": row.get("fighter_name", ""),
                    "division": row.get("division", ""),
                    "ufc_profile_url": row.get("ufc_profile_url", ""),
                    "suggested_search": row.get("suggested_search", ""),
                    "espn_profile_url": "",
                }
            )


def should_skip_fighter(fighter: Dict[str, object]) -> bool:
    if not SKIP_ALREADY_SCRAPED:
        return False
    return bool(str(fighter.get("espn_history_last_updated", "")).strip())


def append_scrape_log(
    rows: List[Dict[str, object]],
    source_url: str,
    status: str,
    message: str,
    fighters_processed: int,
    fighters_updated: int,
    fighters_skipped: int,
    profiles_matched: int,
    manual_required: int,
    fight_rows_collected: int,
    errors_count: int,
) -> List[Dict[str, object]]:
    rows.append(
        {
            "timestamp": current_timestamp(),
            "script_name": SCRIPT_NAME,
            "source_url": source_url,
            "status": status,
            "message": message,
            "fighters_processed": fighters_processed,
            "fighters_updated": fighters_updated,
            "fighters_skipped": fighters_skipped,
            "espn_profiles_matched": profiles_matched,
            "espn_manual_required": manual_required,
            "fight_rows_collected": fight_rows_collected,
            "errors_count": errors_count,
        }
    )
    return rows


def main() -> None:
    log("[1] Loading UFC fighter database...")
    if not FIGHTER_DATABASE_WORKBOOK_PATH.exists():
        raise FileNotFoundError(f"Missing workbook: {FIGHTER_DATABASE_WORKBOOK_PATH}")

    workbook = load_workbook(FIGHTER_DATABASE_WORKBOOK_PATH)
    fighters_columns, fighters = sheet_to_rows(workbook, "fighters_all")
    if not fighters:
        raise RuntimeError("fighters_all sheet is missing or empty.")
    fighters_columns = ensure_columns(fighters_columns, FIGHTERS_ALL_ESPN_COLUMNS)
    log(f"[OK] Loaded {len(fighters)} fighters.")

    log("[2] Loading ESPN mappings...")
    _, mapping_rows = sheet_to_rows(workbook, "espn_fighter_mapping")
    mappings_by_key = {mapping_key(row): row for row in mapping_rows if mapping_key(row)}
    log(f"[OK] Existing ESPN mappings found: {len(mappings_by_key)}")

    _, existing_espn_history_rows = sheet_to_rows(workbook, "espn_fighter_fight_history")
    outcome_columns, outcome_rows = sheet_to_rows(workbook, "fighter_outcome_profiles")
    outcome_columns = ensure_columns(outcome_columns, ESPN_OUTCOME_COLUMNS)
    outcomes_by_key = {mapping_key(row): row for row in outcome_rows if mapping_key(row)}
    scrape_log_columns, scrape_log_rows = sheet_to_rows(workbook, "scrape_log")
    scrape_log_columns = ensure_columns(scrape_log_columns, SCRAPE_LOG_NEW_COLUMNS)

    selected_fighters = fighters
    if TEST_FIGHTER_NAMES:
        wanted = {normalize_name(name) for name in TEST_FIGHTER_NAMES}
        selected_fighters = [fighter for fighter in fighters if normalize_name(fighter.get("fighter_name", "")) in wanted]
    elif MAX_FIGHTERS_TO_SCRAPE is not None:
        selected_fighters = fighters[:MAX_FIGHTERS_TO_SCRAPE]

    session = requests.Session()
    session.headers.update(
        {
            "User-Agent": "OCTANT-V2-ESPNFighterHistoryScraper/1.0 respectful research scraper",
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,application/json;q=0.8,*/*;q=0.7",
        }
    )
    timestamp = current_timestamp()
    processed = 0
    updated = 0
    skipped = 0
    auto_matched = 0
    already_mapped = 0
    manual_required = 0
    fight_rows_collected = 0
    last_5_updated = 0
    errors = 0
    refreshed_fighter_ids: List[str] = []
    refreshed_history_rows: List[Dict[str, object]] = []
    source_urls: List[str] = []
    manual_review_rows: List[Dict[str, object]] = []

    log("[3] Auto-matching ESPN profiles...")
    for index, fighter in enumerate(selected_fighters, start=1):
        key = mapping_key(fighter)
        fighter_name = str(fighter.get("fighter_name") or "Unknown Fighter")
        existing_mapping = mappings_by_key.get(key)
        if existing_mapping and mapping_has_url(existing_mapping):
            mapping = mapping_from_existing_url(fighter, existing_mapping, timestamp)
            already_mapped += 1
        else:
            if existing_mapping and SKIP_ALREADY_MAPPED and str(existing_mapping.get("mapping_status") or "") == "matched":
                mapping = dict(existing_mapping)
                already_mapped += 1
            else:
                mapping = auto_match_espn_profile(session, fighter, timestamp)
                if mapping.get("mapping_status") == "matched":
                    auto_matched += 1
        mappings_by_key[key] = mapping
        merge_fields(fighter, mapping, ["espn_fighter_id", "espn_slug", "espn_profile_url"])
        fighter["espn_mapping_status"] = mapping.get("mapping_status", "")
        fighter["espn_mapping_error"] = "" if mapping.get("mapping_status") == "matched" else mapping.get("mapping_notes", "")
        fighter["espn_last_scraped"] = timestamp

        if mapping.get("mapping_status") == "matched":
            confidence = mapping.get("mapping_confidence") or "medium"
            log(f"[{index}/{len(selected_fighters)}] {fighter_name} — matched {confidence} confidence")
        else:
            manual_required += 1
            manual_review_rows.append(
                {
                    "fighter_id": fighter.get("fighter_id", ""),
                    "fighter_name": fighter.get("fighter_name", ""),
                    "division": fighter.get("division", ""),
                    "ufc_profile_url": fighter.get("fighter_profile_url", ""),
                    "suggested_search": f"ESPN MMA {fighter_name}",
                    "mapping_status": mapping.get("mapping_status", "manual_required"),
                }
            )
            log(f"[{index}/{len(selected_fighters)}] {fighter_name} — manual_required")

    if AUTO_MATCH_ONLY:
        log("[4] Scraping ESPN fight histories...")
        log("[OK] AUTO_MATCH_ONLY=True, skipping ESPN history scrape.")
    else:
        log("[4] Scraping ESPN fight histories...")

    for index, fighter in enumerate(selected_fighters, start=1):
        if AUTO_MATCH_ONLY:
            break
        fighter_name = str(fighter.get("fighter_name") or "Unknown Fighter")
        key = mapping_key(fighter)
        mapping = mappings_by_key.get(key, {})
        espn_url = str(mapping.get("espn_profile_url") or "").strip()
        if mapping.get("mapping_status") == "manual_required":
            skipped += 1
            log(f"[{index}/{len(selected_fighters)}] {fighter_name} — skipped manual_required")
            continue
        if should_skip_fighter(fighter):
            skipped += 1
            log(f"[{index}/{len(selected_fighters)}] {fighter_name} — skipped already scraped")
            continue
        if not espn_url:
            skipped += 1
            log(f"[{index}/{len(selected_fighters)}] {fighter_name} — skipped no ESPN URL")
            continue

        processed += 1
        source_urls.append(espn_url)
        refreshed_fighter_ids.append(str(fighter.get("fighter_id") or ""))
        page_html, fetch_error = fetch_url(session, espn_url)
        if not page_html:
            errors += 1
            fighter["espn_mapping_status"] = "error"
            fighter["espn_mapping_error"] = fetch_error
            log(f"[{index}/{len(selected_fighters)}] {fighter_name} — error fetching ESPN page")
            continue

        try:
            fights = parse_espn_fight_history(page_html)
            history_rows = [build_history_row(fighter, mapping, fight, "success", "", timestamp) for fight in fights]
            refreshed_history_rows.extend(history_rows)
            outcome_updates = build_espn_outcome_fields(history_rows, timestamp)
            merge_fields(fighter, outcome_updates, ESPN_OUTCOME_COLUMNS)
            outcome_row = outcomes_by_key.get(key) or {
                "fighter_id": fighter.get("fighter_id", ""),
                "fighter_name": fighter.get("fighter_name", ""),
                "fighter_slug": fighter.get("fighter_slug", ""),
                "division": fighter.get("division", ""),
                "record": fighter.get("record", ""),
            }
            merge_fields(outcome_row, outcome_updates, ESPN_OUTCOME_COLUMNS)
            outcomes_by_key[key] = outcome_row
            fight_rows_collected += len(history_rows)
            if history_rows:
                last_5_updated += 1
            updated += 1
            log(f"[{index}/{len(selected_fighters)}] {fighter_name} — {len(history_rows)} fight rows collected")
        except Exception as exc:
            errors += 1
            log(f"[{index}/{len(selected_fighters)}] {fighter_name} — error parsing ESPN history: {exc}")

    log("[5] Writing workbook and review files...")
    backup_path = make_backup()
    final_mapping_rows = sorted(mappings_by_key.values(), key=lambda row: str(row.get("fighter_name") or "").lower())
    final_history_rows = preserve_unscraped_rows(existing_espn_history_rows, refreshed_history_rows, refreshed_fighter_ids)
    final_history_rows.sort(
        key=lambda row: (
            str(row.get("fighter_name") or "").lower(),
            -parse_date(row.get("fight_date", ""))[0].toordinal(),
        )
    )
    final_outcome_rows = sorted(outcomes_by_key.values(), key=lambda row: str(row.get("fighter_name") or "").lower())
    status = "success" if errors == 0 else "partial_success"
    message = "ESPN fight history scrape complete." if errors == 0 else "ESPN fight history scrape completed with errors."
    scrape_log_rows = append_scrape_log(
        scrape_log_rows,
        "; ".join(source_urls[:5]) + ("; ..." if len(source_urls) > 5 else ""),
        status,
        message,
        len(selected_fighters),
        updated,
        skipped,
        auto_matched + already_mapped,
        manual_required,
        fight_rows_collected,
        errors,
    )

    clear_and_write_sheet(workbook, "fighters_all", fighters, fighters_columns)
    clear_and_write_sheet(workbook, "espn_fighter_mapping", final_mapping_rows, ESPN_MAPPING_COLUMNS)
    clear_and_write_sheet(workbook, "espn_fighter_fight_history", final_history_rows, ESPN_FIGHT_HISTORY_COLUMNS)
    clear_and_write_sheet(workbook, "fighter_outcome_profiles", final_outcome_rows, outcome_columns)
    clear_and_write_sheet(workbook, "scrape_log", scrape_log_rows, scrape_log_columns)
    workbook.save(FIGHTER_DATABASE_WORKBOOK_PATH)
    write_manual_review_files(
        manual_review_rows,
        timestamp,
        len(selected_fighters),
        auto_matched,
        already_mapped,
        errors,
    )

    log(f"[OK] Backup saved: {backup_path.relative_to(PROJECT_ROOT)}")
    log(f"[OK] Updated {FIGHTER_DATABASE_WORKBOOK_PATH.relative_to(PROJECT_ROOT)}")
    log(f"[OK] Manual review file saved: {MANUAL_REVIEW_MD_PATH.relative_to(PROJECT_ROOT)}")
    log(f"[OK] Manual review CSV saved: {MANUAL_REVIEW_CSV_PATH.relative_to(PROJECT_ROOT)}")
    log("")
    log("Summary:")
    log(f"fighters processed: {len(selected_fighters)}")
    log(f"auto matched: {auto_matched}")
    log(f"already mapped: {already_mapped}")
    log(f"manual mappings needed: {manual_required}")
    log(f"fight rows collected: {fight_rows_collected}")
    log(f"last 5 updated: {last_5_updated}")
    log(f"errors: {errors}")


if __name__ == "__main__":
    main()
