#!/usr/bin/env python3
"""
OCTANT V2 UFC fighter fight history and outcome profile scraper.

This script reads output/ufc_fighter_database.xlsx, visits UFC.com fighter
profile pages from fighters_all, and creates fight-history/outcome-profile
workbook sheets.

It intentionally does not touch the V1 scraper, run_all.py, odds collector,
AI analysis runner, n8n workflow, or frontend.
"""

from __future__ import annotations

import html
import json
import re
import shutil
import time
from datetime import datetime
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple
from urllib.parse import parse_qsl, urlencode, urlparse, urlunparse

import requests
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


SCRIPT_NAME = "ufc_fighter_fight_history_scraper.py"
FIGHT_HISTORY_REQUEST_DELAY_SECONDS = 1.0
REQUEST_TIMEOUT_SECONDS = 30
REQUEST_RETRIES = 2
MAX_ATHLETE_RECORD_PAGES = 4

# For testing, set this to 10. Use None to scrape every fighter in fighters_all.
MAX_FIGHTERS_TO_SCRAPE = None

# When True, successful outcome profiles with an update timestamp are skipped.
SKIP_ALREADY_SCRAPED = False

PROJECT_ROOT = Path(__file__).resolve().parents[1]
OUTPUT_DIR = PROJECT_ROOT / "output"
BACKUP_DIR = OUTPUT_DIR / "backups"
FIGHTER_DATABASE_WORKBOOK_PATH = OUTPUT_DIR / "ufc_fighter_database.xlsx"


FIGHT_HISTORY_COLUMNS = [
    "fighter_id",
    "fighter_name",
    "fighter_slug",
    "fighter_profile_url",
    "fight_date",
    "opponent_name",
    "result",
    "method",
    "method_group",
    "round",
    "time",
    "event_name",
    "bout_weight_class",
    "source_url",
    "history_scrape_status",
    "history_scrape_error",
    "history_last_scraped",
]

OUTCOME_PROFILE_COLUMNS = [
    "fighter_id",
    "fighter_name",
    "fighter_slug",
    "division",
    "record",
    "total_recorded_fights",
    "wins_total",
    "losses_total",
    "draws_total",
    "nc_total",
    "ko_tko_wins",
    "sub_wins",
    "dec_wins",
    "other_wins",
    "ko_tko_losses",
    "sub_losses",
    "dec_losses",
    "other_losses",
    "ko_tko_win_fraction",
    "sub_win_fraction",
    "dec_win_fraction",
    "ko_tko_loss_fraction",
    "sub_loss_fraction",
    "dec_loss_fraction",
    "ko_tko_win_pct",
    "sub_win_pct",
    "dec_win_pct",
    "ko_tko_loss_pct",
    "sub_loss_pct",
    "dec_loss_pct",
    "finish_win_total",
    "finish_win_fraction",
    "finish_win_pct",
    "decision_win_fraction",
    "decision_win_pct",
    "finish_loss_total",
    "finish_loss_fraction",
    "finish_loss_pct",
    "last_5_results",
    "last_5_methods",
    "last_5_summary",
    "outcome_profile_status",
    "outcome_profile_error",
    "outcome_last_updated",
    "source_url",
    "stats_records_ko_wins",
    "stats_records_sub_wins",
    "stats_records_first_round_finishes",
    "outcome_method_source",
]

FIGHTERS_ALL_OUTCOME_COLUMNS = [
    "total_recorded_fights",
    "wins_total",
    "losses_total",
    "draws_total",
    "nc_total",
    "ko_tko_wins",
    "sub_wins",
    "dec_wins",
    "ko_tko_win_fraction",
    "sub_win_fraction",
    "dec_win_fraction",
    "ko_tko_win_pct",
    "sub_win_pct",
    "dec_win_pct",
    "ko_tko_losses",
    "sub_losses",
    "dec_losses",
    "ko_tko_loss_fraction",
    "sub_loss_fraction",
    "dec_loss_fraction",
    "ko_tko_loss_pct",
    "sub_loss_pct",
    "dec_loss_pct",
    "finish_win_total",
    "finish_win_fraction",
    "finish_win_pct",
    "decision_win_fraction",
    "decision_win_pct",
    "finish_loss_total",
    "finish_loss_fraction",
    "finish_loss_pct",
    "last_5_results",
    "last_5_methods",
    "last_5_summary",
    "outcome_profile_status",
    "outcome_last_updated",
    "stats_records_ko_wins",
    "stats_records_sub_wins",
    "stats_records_first_round_finishes",
    "outcome_method_source",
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
    "fight_rows_collected",
    "errors_count",
    "invalid_rows_skipped",
    "duplicate_rows_removed",
]

DATE_FORMATS = [
    "%b %d, %Y",
    "%b. %d, %Y",
    "%B %d, %Y",
    "%m/%d/%Y",
    "%Y-%m-%d",
    "%d %b %Y",
    "%d %B %Y",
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


def normalize_key(value: object) -> str:
    text = clean_text(value).lower()
    text = re.sub(r"[^a-z0-9]+", "_", text)
    return text.strip("_")


def compact_debug_text(value: object, limit: int = 120) -> str:
    text = clean_text(value)
    return text[:limit] + ("..." if len(text) > limit else "")


def make_backup() -> Path:
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = BACKUP_DIR / f"ufc_fighter_database_backup_fight_history_clean_fix_{timestamp}.xlsx"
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
            time.sleep(FIGHT_HISTORY_REQUEST_DELAY_SECONDS)
            return response.text, ""
        except requests.RequestException as exc:
            last_error = str(exc)
            if attempt <= REQUEST_RETRIES:
                time.sleep(FIGHT_HISTORY_REQUEST_DELAY_SECONDS * attempt)
    return None, last_error


def normalize_result(value: object) -> str:
    text = clean_text(value).upper()
    if text in {"W", "WIN"}:
        return "W"
    if text in {"L", "LOSS", "LOSE"}:
        return "L"
    if text in {"D", "DRAW"}:
        return "D"
    if text in {"NC", "NO CONTEST"}:
        return "NC"
    return "UNKNOWN"


def clean_method_text(value: object) -> str:
    text = clean_text(value)
    if not text:
        return ""

    text = re.sub(r"\bWatch Replay\b", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"\bFight Card\b", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"\bLast Fight\b", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"\bMethod\b", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"\s+", " ", text).strip(" -|")
    return text.strip()


def normalize_method_group(method: object, result: object) -> str:
    result_text = normalize_result(result)
    method_text = clean_method_text(method).upper()

    if result_text == "D":
        return "DRAW"
    if result_text == "NC":
        return "NC"
    if not method_text:
        return "UNKNOWN"
    if "SUB" in method_text or "SUBMISSION" in method_text:
        return "SUB"
    if re.search(r"\b(?:KO|TKO|KO/TKO)\b", method_text):
        return "KO_TKO"
    if "DEC" in method_text or "DECISION" in method_text:
        return "DEC"
    if "DQ" in method_text or "DISQUAL" in method_text:
        return "DQ"
    return "OTHER"


def parse_record_totals(record: object) -> Tuple[Optional[int], Optional[int], Optional[int]]:
    match = re.search(r"(\d+)\s*-\s*(\d+)\s*-\s*(\d+)", clean_text(record))
    if not match:
        return None, None, None
    wins, losses, draws = match.groups()
    return int(wins), int(losses), int(draws)


def parse_fight_date(value: object) -> Tuple[datetime, str]:
    text = clean_text(value)
    for date_format in DATE_FORMATS:
        try:
            return datetime.strptime(text, date_format), text
        except ValueError:
            continue
    return datetime.min, text


def fraction(numerator: int, denominator: int) -> str:
    return f"{numerator}/{denominator}" if denominator else ""


def pct(numerator: int, denominator: int) -> object:
    return round((numerator / denominator) * 100, 1) if denominator else ""


def compact_method_group(method_group: str) -> str:
    if method_group == "KO_TKO":
        return "KO/TKO"
    return method_group


def format_last_5_summary_row(row: Dict[str, object]) -> str:
    result = clean_text(row.get("result", ""))
    method = compact_method_group(clean_text(row.get("method_group", "")))
    opponent = clean_text(row.get("opponent_name", ""))
    round_value = clean_text(row.get("round", ""))
    time_value = clean_text(row.get("time", ""))

    parts = [part for part in [result, method] if part]
    summary = " ".join(parts).strip()
    if opponent:
        summary = f"{summary} vs {opponent}".strip()
    if round_value:
        summary = f"{summary} RD {round_value}".strip()
    if time_value:
        summary = f"{summary} {time_value}".strip()
    return summary


def slug_key(row: Dict[str, object]) -> str:
    return str(row.get("fighter_slug") or row.get("fighter_profile_url") or "").strip()


def fighter_profile_slug(value: object) -> str:
    text = clean_text(value).strip().rstrip("/")
    if not text:
        return ""
    if "/athlete/" in text:
        return text.split("/athlete/", 1)[1].split("/", 1)[0].split("?", 1)[0]
    return text.split("?", 1)[0]


def title_from_slug(value: object) -> str:
    slug = fighter_profile_slug(value)
    return " ".join(part.capitalize() for part in slug.split("-") if part)


def normalize_name_for_match(value: object) -> str:
    return re.sub(r"[^a-z0-9]+", "", clean_text(value).lower())


def extract_section(page_html: str, start_labels: Iterable[str], stop_labels: Iterable[str]) -> str:
    starts = [re.escape(label).replace(r"\ ", r"\s+") for label in start_labels]
    start_match = re.search("|".join(starts), page_html, flags=re.IGNORECASE)
    if not start_match:
        return ""

    stop_patterns = [re.escape(label).replace(r"\ ", r"\s+") for label in stop_labels]
    stop_match = re.search("|".join(stop_patterns), page_html[start_match.end() :], flags=re.IGNORECASE)
    end = start_match.end() + stop_match.start() if stop_match else len(page_html)
    return page_html[start_match.start() : end]


def extract_stats_records_section(page_html: str) -> str:
    return extract_section(
        page_html,
        ["Stats & Records", "Stats and Records"],
        ["Athlete Record", "Fight History", "Bio", "Q&A", "More"],
    )


def extract_athlete_record_section(page_html: str) -> str:
    container_matches = re.findall(
        r'<div\b[^>]*id=["\']athlete-record["\'][^>]*>(.*?)(?=<div\b[^>]*class=["\'][^"\']*(?:faq-athlete|view-faq-athlete|c-cta-block--footer)[^"\']*["\']|<section\b[^>]*class=["\'][^"\']*faq|</main>|</body>|$)',
        page_html,
        flags=re.IGNORECASE | re.DOTALL,
    )
    if container_matches:
        return "\n".join(container_matches)

    return extract_section(
        page_html,
        ["Athlete Record", "Fight History"],
        ["Bio", "Q&A", "More"],
    )


def extract_int_before_label(text: str, labels: Iterable[str]) -> object:
    for label in labels:
        label_pattern = re.escape(label).replace(r"\ ", r"\s+")
        patterns = [
            rf"\b(\d+)\b\s+{label_pattern}\b",
            rf"\b{label_pattern}\b\s+(\d+)\b",
        ]
        for pattern in patterns:
            match = re.search(pattern, text, flags=re.IGNORECASE)
            if match:
                return int(match.group(1))
    return ""


def parse_stats_records(page_html: str) -> Dict[str, object]:
    section = extract_stats_records_section(page_html)
    text = clean_text(section)
    if not text:
        return {
            "stats_records_ko_wins": "",
            "stats_records_sub_wins": "",
            "stats_records_first_round_finishes": "",
            "stats_records_found": False,
        }

    return {
        "stats_records_ko_wins": extract_int_before_label(
            text,
            ["Wins by Knockout", "Wins by KO/TKO", "Wins by KO", "KO/TKO Wins", "KO Wins"],
        ),
        "stats_records_sub_wins": extract_int_before_label(
            text,
            ["Wins by Submission", "Submission Wins", "Wins by SUB", "SUB Wins"],
        ),
        "stats_records_first_round_finishes": extract_int_before_label(
            text,
            ["First Round Finishes", "1st Round Finishes"],
        ),
        "stats_records_found": True,
    }


def extract_tables(page_html: str) -> List[List[Dict[str, str]]]:
    table_rows: List[List[Dict[str, str]]] = []
    for table_html in re.findall(r"<table\b.*?</table>", page_html, flags=re.IGNORECASE | re.DOTALL):
        table_text = clean_text(table_html).lower()
        if not any(word in table_text for word in ["result", "method", "opponent", "round", "event"]):
            continue

        header_cells = re.findall(r"<th\b[^>]*>(.*?)</th>", table_html, flags=re.IGNORECASE | re.DOTALL)
        headers = [normalize_key(cell) for cell in header_cells]
        rows: List[Dict[str, str]] = []

        for row_html in re.findall(r"<tr\b[^>]*>(.*?)</tr>", table_html, flags=re.IGNORECASE | re.DOTALL):
            if re.search(r"<th\b", row_html, flags=re.IGNORECASE):
                continue
            cells = re.findall(r"<t[dh]\b[^>]*>(.*?)</t[dh]>", row_html, flags=re.IGNORECASE | re.DOTALL)
            if len(cells) < 2:
                continue
            if headers and len(cells) == len(headers):
                row = {headers[index]: clean_text(cell) for index, cell in enumerate(cells)}
            else:
                row = {f"column_{index}": clean_text(cell) for index, cell in enumerate(cells)}
            if any(row.values()):
                rows.append(row)

        if rows:
            table_rows.append(rows)

    return table_rows


def row_value(row: Dict[str, object], possible_keys: Iterable[str]) -> str:
    normalized_lookup = {normalize_key(key): value for key, value in row.items()}
    for key in possible_keys:
        value = normalized_lookup.get(normalize_key(key))
        if value:
            return clean_text(value)
    return ""


def table_row_to_fight(row: Dict[str, object]) -> Dict[str, str]:
    method = clean_method_text(row_value(row, ["method", "method_result", "win_method"]))
    result = normalize_result(row_value(row, ["result", "w_l", "wl", "outcome"]))
    return {
        "fight_date": row_value(row, ["date", "fight_date", "event_date"]),
        "opponent_name": row_value(row, ["opponent", "fighter", "name"]),
        "result": result,
        "method": method,
        "method_group": normalize_method_group(method, result),
        "round": row_value(row, ["round", "rnd"]),
        "time": row_value(row, ["time"]),
        "event_name": row_value(row, ["event", "event_name"]),
        "bout_weight_class": row_value(row, ["weight_class", "bout_weight_class", "division"]),
    }


def extract_class_value(chunk: str, class_keywords: Iterable[str]) -> str:
    keywords = "|".join(re.escape(keyword) for keyword in class_keywords)
    patterns = [
        rf'<[^>]+class=["\'][^"\']*(?:{keywords})[^"\']*["\'][^>]*>(.*?)</[^>]+>',
        rf'<[^>]+data-label=["\'][^"\']*(?:{keywords})[^"\']*["\'][^>]*>(.*?)</[^>]+>',
    ]
    for pattern in patterns:
        match = re.search(pattern, chunk, flags=re.IGNORECASE | re.DOTALL)
        if match:
            return clean_text(match.group(1))
    return ""


def extract_labeled_value(text: str, labels: Iterable[str]) -> str:
    for label in labels:
        pattern = rf"\b{re.escape(label)}\b\s*:?\s+(.+?)(?=\s+\b(?:result|opponent|method|round|time|event|weight class|date)\b\s*:?\s+|$)"
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if match:
            return clean_text(match.group(1))
    return ""


def extract_result_pairs(chunk: str) -> Dict[str, str]:
    pairs: Dict[str, str] = {}
    pattern = (
        r'<div\b[^>]*class=["\'][^"\']*c-card-event--athlete-results__result-label[^"\']*["\'][^>]*>(.*?)</div>'
        r'\s*<div\b[^>]*class=["\'][^"\']*c-card-event--athlete-results__result-text[^"\']*["\'][^>]*>(.*?)</div>'
    )
    for label, value in re.findall(pattern, chunk, flags=re.IGNORECASE | re.DOTALL):
        pairs[normalize_key(label)] = clean_text(value)
    return pairs


def extract_ufc_card_athletes(chunk: str) -> List[Dict[str, str]]:
    athletes: List[Dict[str, str]] = []
    pattern = (
        r'<div\b[^>]*class=["\']([^"\']*c-card-event--athlete-results__(?:red|blue)-image[^"\']*)["\'][^>]*>'
        r'.*?<a\b[^>]*href=["\']([^"\']*/athlete/([^"\']+))["\'][^>]*>'
        r'(.*?)</a>'
    )
    for class_value, href, slug, body in re.findall(pattern, chunk, flags=re.IGNORECASE | re.DOTALL):
        alt_match = re.search(r'<img\b[^>]*alt=["\']([^"\']*)["\']', body, flags=re.IGNORECASE | re.DOTALL)
        alt = alt_match.group(1) if alt_match else ""
        class_text = clean_text(class_value).lower()
        result = "UNKNOWN"
        if re.search(r"\bwin\b", class_text):
            result = "W"
        elif re.search(r"\bloss\b|\bloss\b", class_text):
            result = "L"
        athletes.append(
            {
                "slug": fighter_profile_slug(slug),
                "name": clean_text(alt) or title_from_slug(slug),
                "href": href,
                "result": result,
            }
        )
    return athletes


def infer_current_fighter_slug(fighter: Optional[Dict[str, object]]) -> str:
    if not fighter:
        return ""
    return (
        fighter_profile_slug(fighter.get("fighter_slug", ""))
        or fighter_profile_slug(fighter.get("fighter_profile_url", ""))
    )


def infer_current_fighter_name(fighter: Optional[Dict[str, object]]) -> str:
    return clean_text(fighter.get("fighter_name", "")) if fighter else ""


def ufc_athlete_result_card_to_fight(chunk: str, fighter: Optional[Dict[str, object]] = None) -> Dict[str, str]:
    labels = extract_result_pairs(chunk)
    athletes = extract_ufc_card_athletes(chunk)
    current_slug = infer_current_fighter_slug(fighter)
    current_name_key = normalize_name_for_match(infer_current_fighter_name(fighter))
    current_athlete: Dict[str, str] = {}

    if current_slug:
        current_athlete = next((athlete for athlete in athletes if athlete.get("slug") == current_slug), {})
    if not current_athlete and current_name_key:
        current_athlete = next(
            (athlete for athlete in athletes if normalize_name_for_match(athlete.get("name", "")) == current_name_key),
            {},
        )

    opponent = ""
    if current_athlete:
        opponent_athlete = next((athlete for athlete in athletes if athlete is not current_athlete), {})
        opponent = opponent_athlete.get("name", "") or title_from_slug(opponent_athlete.get("slug", ""))
    elif len(athletes) == 2:
        opponent = athletes[1].get("name", "") or title_from_slug(athletes[1].get("slug", ""))

    method = clean_method_text(labels.get("method", ""))
    result = normalize_result(current_athlete.get("result", ""))
    return {
        "fight_date": extract_class_value(chunk, ["c-card-event--athlete-results__date", "date"]),
        "opponent_name": opponent,
        "result": result,
        "method": method,
        "method_group": normalize_method_group(method, result),
        "round": labels.get("round", ""),
        "time": labels.get("time", ""),
        "event_name": "",
        "bout_weight_class": "",
    }


def card_chunk_to_fight(chunk: str, fighter: Optional[Dict[str, object]] = None) -> Dict[str, str]:
    if "c-card-event--athlete-results" in chunk:
        return ufc_athlete_result_card_to_fight(chunk, fighter)

    text = clean_text(chunk)
    method = clean_method_text(extract_class_value(chunk, ["method"]) or extract_labeled_value(text, ["method"]))
    result = normalize_result(
        extract_class_value(chunk, ["result", "outcome", "status"]) or extract_labeled_value(text, ["result"])
    )
    opponent = (
        extract_class_value(chunk, ["opponent"])
        or extract_labeled_value(text, ["opponent"])
        or extract_first_athlete_name(chunk)
    )
    return {
        "fight_date": extract_class_value(chunk, ["date"]) or extract_labeled_value(text, ["date"]),
        "opponent_name": opponent,
        "result": result,
        "method": method,
        "method_group": normalize_method_group(method, result),
        "round": extract_class_value(chunk, ["round"]) or extract_labeled_value(text, ["round"]),
        "time": extract_class_value(chunk, ["time"]) or extract_labeled_value(text, ["time"]),
        "event_name": extract_class_value(chunk, ["event", "headline"]) or extract_labeled_value(text, ["event"]),
        "bout_weight_class": extract_class_value(chunk, ["weight", "division"]) or extract_labeled_value(text, ["weight class"]),
    }


def extract_first_athlete_name(chunk: str) -> str:
    match = re.search(r'<a[^>]+href=["\'][^"\']*/athlete/[^"\']+["\'][^>]*>(.*?)</a>', chunk, flags=re.IGNORECASE | re.DOTALL)
    return clean_text(match.group(1)) if match else ""


def extract_card_fights(page_html: str, fighter: Optional[Dict[str, object]] = None) -> List[Dict[str, str]]:
    fights: List[Dict[str, str]] = []
    for chunk in re.findall(
        r'<article\b[^>]*class=["\'][^"\']*c-card-event--athlete-results[^"\']*["\'][^>]*>.*?</article>',
        page_html,
        flags=re.IGNORECASE | re.DOTALL,
    ):
        fight = ufc_athlete_result_card_to_fight(chunk, fighter)
        if has_fight_signal(fight):
            fights.append(fight)

    patterns = [
        r'<article\b[^>]*class=["\'][^"\']*(?:fight|result|record)[^"\']*["\'][^>]*>.*?</article>',
        r'<div\b[^>]*class=["\'][^"\']*(?:fight|result|athlete-results|record)[^"\']*["\'][^>]*>.*?</div>\s*</div>',
    ]
    for pattern in patterns:
        for chunk in re.findall(pattern, page_html, flags=re.IGNORECASE | re.DOTALL):
            text = clean_text(chunk).lower()
            if not any(word in text for word in ["method", "round", "result", "win", "loss", "opponent"]):
                continue
            if "c-card-event--athlete-results" in chunk:
                continue
            fight = card_chunk_to_fight(chunk, fighter)
            if has_fight_signal(fight):
                fights.append(fight)
    return fights


def json_objects_from_scripts(page_html: str) -> List[object]:
    objects: List[object] = []
    for script_body in re.findall(r"<script\b[^>]*>(.*?)</script>", page_html, flags=re.IGNORECASE | re.DOTALL):
        body = html.unescape(script_body).strip()
        if not body:
            continue

        candidates = []
        if body.startswith("{") or body.startswith("["):
            candidates.append(body)

        for match in re.findall(r"({[^{}]*(?:method|opponent|result|round|time|event)[^{}]*})", body, flags=re.IGNORECASE):
            candidates.append(match)

        for candidate in candidates:
            try:
                objects.append(json.loads(candidate))
            except json.JSONDecodeError:
                continue
    return objects


def walk_json(value: object) -> Iterable[Dict[str, object]]:
    if isinstance(value, dict):
        yield value
        for child in value.values():
            yield from walk_json(child)
    elif isinstance(value, list):
        for child in value:
            yield from walk_json(child)


def json_dict_to_fight(item: Dict[str, object]) -> Dict[str, str]:
    method = clean_method_text(row_value(item, ["method", "methodResult", "winMethod", "finish", "resultMethod"]))
    result = normalize_result(row_value(item, ["result", "outcome", "wl", "w_l", "status"]))
    return {
        "fight_date": row_value(item, ["date", "fightDate", "eventDate"]),
        "opponent_name": row_value(item, ["opponent", "opponentName", "opponent_name"]),
        "result": result,
        "method": method,
        "method_group": normalize_method_group(method, result),
        "round": row_value(item, ["round", "rnd"]),
        "time": row_value(item, ["time", "finishTime"]),
        "event_name": row_value(item, ["event", "eventName", "event_name"]),
        "bout_weight_class": row_value(item, ["weightClass", "weight_class", "division"]),
    }


def extract_json_fights(page_html: str) -> List[Dict[str, str]]:
    fights: List[Dict[str, str]] = []
    for obj in json_objects_from_scripts(page_html):
        for item in walk_json(obj):
            normalized_keys = {normalize_key(key) for key in item.keys()}
            if not ({"method", "result", "opponent"} & normalized_keys):
                continue
            fight = json_dict_to_fight(item)
            if has_fight_signal(fight):
                fights.append(fight)
    return fights


def has_fight_signal(fight: Dict[str, str]) -> bool:
    return bool(
        fight.get("opponent_name")
        or fight.get("method")
        or fight.get("event_name")
        or fight.get("fight_date")
    )


def invalid_row_reason(fight: Dict[str, str]) -> str:
    values = [clean_text(fight.get(key, "")) for key in ["fight_date", "opponent_name", "method", "round", "time", "event_name", "result"]]
    joined = " ".join(value for value in values if value)
    normalized = joined.lower()
    method = clean_text(fight.get("method", ""))
    event_name = clean_text(fight.get("event_name", ""))
    opponent_name = clean_text(fight.get("opponent_name", ""))
    real_signal_count = len([value for value in values if value and value != "UNKNOWN"])
    method_round_time_count = len([fight.get("method"), fight.get("round"), fight.get("time")])

    if not joined:
        return "blank row"
    if normalized in {"win", "loss", "method", "last fight", "watch replay", "fight card", "watch replay fight card"}:
        return "label/button text"
    if re.search(r"\bwatch replay\b|\bfight card\b", normalized) and not (opponent_name or fight.get("fight_date")):
        return "replay/card button without fight identity"
    if re.fullmatch(r"(?:ko/tko|ko|tko|submission|sub|decision|dec)\s+\d+\s*\(\d+%?\)", method, flags=re.IGNORECASE):
        return "stats summary method card"
    if re.search(r"\bWins by (?:Knockout|KO|KO/TKO|Submission|SUB)\b|\bFirst Round Finishes\b", joined, flags=re.IGNORECASE):
        return "stats records summary text"
    if not opponent_name and event_name.lower() in {"", "last fight", "win", "loss", "method", "watch replay", "fight card"}:
        return "no opponent and generic event"
    if not fight.get("fight_date") and not opponent_name and method_round_time_count < 3:
        return "not enough fight fields"
    if real_signal_count < 2:
        return "fewer than two fight signals"
    return ""


def is_valid_fight_row(fight: Dict[str, str]) -> bool:
    return invalid_row_reason(fight) == ""


def dedupe_fights(fights: List[Dict[str, str]]) -> Tuple[List[Dict[str, str]], int]:
    seen = set()
    unique: List[Dict[str, str]] = []
    duplicates = 0
    for fight in fights:
        key = (
            clean_text(fight.get("fighter_id", "")).lower(),
            clean_text(fight.get("fight_date", "")).lower(),
            clean_text(fight.get("opponent_name", "")).lower(),
            clean_text(fight.get("method", "")).lower(),
            clean_text(fight.get("round", "")).lower(),
            clean_text(fight.get("time", "")).lower(),
            clean_text(fight.get("event_name", "")).lower(),
        )
        if key in seen:
            duplicates += 1
            continue
        seen.add(key)
        unique.append(fight)
    return unique, duplicates


def sort_fights_newest_first(fights: List[Dict[str, str]]) -> List[Dict[str, str]]:
    indexed = list(enumerate(fights))

    def sort_key(item: Tuple[int, Dict[str, str]]) -> Tuple[datetime, int]:
        index, fight = item
        parsed, _ = parse_fight_date(fight.get("fight_date", ""))
        return parsed, -index

    if any(parse_fight_date(fight.get("fight_date", ""))[0] != datetime.min for fight in fights):
        return [fight for _, fight in sorted(indexed, key=sort_key, reverse=True)]
    return fights


def with_query_page(url: str, page_number: int) -> str:
    parsed = urlparse(url)
    query = dict(parse_qsl(parsed.query, keep_blank_values=True))
    query["page"] = str(page_number)
    return urlunparse(parsed._replace(query=urlencode(query)))


def collect_athlete_record_html(
    session: requests.Session,
    profile_url: str,
    initial_html: str,
    fighter: Dict[str, object],
) -> str:
    combined_html = initial_html
    fights, _, _, _ = parse_fight_history(combined_html, fighter)
    page_number = 1

    while len(fights) < 5 and page_number <= MAX_ATHLETE_RECORD_PAGES:
        page_url = with_query_page(profile_url, page_number)
        page_html, page_error = fetch_profile_page(session, page_url)
        if page_error or not page_html:
            break
        combined_html += "\n" + page_html
        fights, _, _, _ = parse_fight_history(combined_html, fighter)
        page_number += 1

    return combined_html


def parse_fight_history(
    page_html: str,
    fighter: Optional[Dict[str, object]] = None,
) -> Tuple[List[Dict[str, str]], int, int, List[str]]:
    athlete_record_section = extract_athlete_record_section(page_html)
    if not athlete_record_section:
        return [], 0, 0, ["Athlete Record section not found"]

    candidates: List[Dict[str, str]] = []
    for table in extract_tables(athlete_record_section):
        candidates.extend(table_row_to_fight(row) for row in table)
    candidates.extend(extract_card_fights(athlete_record_section, fighter))
    candidates.extend(extract_json_fights(athlete_record_section))

    invalid_examples: List[str] = []
    valid_fights: List[Dict[str, str]] = []
    invalid_count = 0
    for fight in candidates:
        reason = invalid_row_reason(fight)
        if reason:
            invalid_count += 1
            if len(invalid_examples) < 3:
                invalid_examples.append(f"{reason}: {compact_debug_text(' | '.join(str(value) for value in fight.values()))}")
            continue
        valid_fights.append(fight)

    deduped_fights, duplicate_count = dedupe_fights(valid_fights)
    return sort_fights_newest_first(deduped_fights), invalid_count, duplicate_count, invalid_examples


def build_history_row(
    fighter: Dict[str, object],
    fight: Dict[str, str],
    status: str,
    error: str,
    timestamp: str,
) -> Dict[str, object]:
    result = normalize_result(fight.get("result", ""))
    method = clean_method_text(fight.get("method", ""))
    return {
        "fighter_id": fighter.get("fighter_id", ""),
        "fighter_name": fighter.get("fighter_name", ""),
        "fighter_slug": fighter.get("fighter_slug", ""),
        "fighter_profile_url": fighter.get("fighter_profile_url", ""),
        "fight_date": clean_text(fight.get("fight_date", "")),
        "opponent_name": clean_text(fight.get("opponent_name", "")),
        "result": result,
        "method": method,
        "method_group": normalize_method_group(method, result),
        "round": clean_text(fight.get("round", "")),
        "time": clean_text(fight.get("time", "")),
        "event_name": clean_text(fight.get("event_name", "")),
        "bout_weight_class": clean_text(fight.get("bout_weight_class", "")),
        "source_url": fighter.get("fighter_profile_url", ""),
        "history_scrape_status": status,
        "history_scrape_error": error,
        "history_last_scraped": timestamp,
    }


def blank_history_row(fighter: Dict[str, object], status: str, error: str, timestamp: str) -> Dict[str, object]:
    return build_history_row(fighter, {}, status, error, timestamp)


def build_outcome_profile(
    fighter: Dict[str, object],
    history_rows: List[Dict[str, object]],
    stats_records: Dict[str, object],
    status: str,
    error: str,
    timestamp: str,
) -> Dict[str, object]:
    real_fights = [row for row in history_rows if row.get("opponent_name") or row.get("method") or row.get("fight_date")]
    wins = [row for row in real_fights if row.get("result") == "W"]
    losses = [row for row in real_fights if row.get("result") == "L"]
    draws = [row for row in real_fights if row.get("result") == "D"]
    no_contests = [row for row in real_fights if row.get("result") == "NC"]

    record_wins, record_losses, record_draws = parse_record_totals(fighter.get("record", ""))
    stats_ko_wins = stats_records.get("stats_records_ko_wins", "")
    stats_sub_wins = stats_records.get("stats_records_sub_wins", "")
    stats_first_round_finishes = stats_records.get("stats_records_first_round_finishes", "")
    has_stats_records_summary = bool(stats_records.get("stats_records_found")) and (
        stats_ko_wins != "" or stats_sub_wins != ""
    )

    if has_stats_records_summary and record_wins is not None:
        wins_total = record_wins
        ko_tko_wins = int(stats_ko_wins or 0)
        sub_wins = int(stats_sub_wins or 0)
        other_wins = 0
        dec_wins = max(wins_total - ko_tko_wins - sub_wins - other_wins, 0)
        outcome_method_source = "stats_records_summary"
    else:
        wins_total = len(wins)
        ko_tko_wins = count_method(wins, "KO_TKO")
        sub_wins = count_method(wins, "SUB")
        dec_wins = count_method(wins, "DEC")
        other_wins = len([row for row in wins if row.get("method_group") not in {"KO_TKO", "SUB", "DEC"}])
        outcome_method_source = "fight_history_fallback" if real_fights else "no_history_found"

    ko_tko_losses = count_method(losses, "KO_TKO")
    sub_losses = count_method(losses, "SUB")
    dec_losses = count_method(losses, "DEC")
    other_losses = len([row for row in losses if row.get("method_group") not in {"KO_TKO", "SUB", "DEC"}])

    losses_total = record_losses if has_stats_records_summary and record_losses is not None else len(losses)
    draws_total = record_draws if has_stats_records_summary and record_draws is not None else len(draws)
    finish_win_total = ko_tko_wins + sub_wins
    finish_loss_total = ko_tko_losses + sub_losses
    last_5 = real_fights[:5]
    warnings: List[str] = []
    if outcome_method_source == "fight_history_fallback" and record_wins is not None and wins_total and record_wins != wins_total:
        warnings.append(f"parsed wins {wins_total} differ from record wins {record_wins}")
    if outcome_method_source == "fight_history_fallback" and record_losses is not None and losses_total and record_losses != losses_total:
        warnings.append(f"parsed losses {losses_total} differ from record losses {record_losses}")
    if outcome_method_source == "fight_history_fallback" and record_draws is not None and draws and record_draws != len(draws):
        warnings.append(f"parsed draws {len(draws)} differ from record draws {record_draws}")
    if has_stats_records_summary and ko_tko_wins + sub_wins + other_wins > wins_total:
        warnings.append("stats records method wins exceed record wins")

    full_error = "; ".join([part for part in [error, *warnings] if part])

    return {
        "fighter_id": fighter.get("fighter_id", ""),
        "fighter_name": fighter.get("fighter_name", ""),
        "fighter_slug": fighter.get("fighter_slug", ""),
        "division": fighter.get("division", ""),
        "record": fighter.get("record", ""),
        "total_recorded_fights": len(real_fights),
        "wins_total": wins_total,
        "losses_total": losses_total,
        "draws_total": draws_total,
        "nc_total": len(no_contests),
        "ko_tko_wins": ko_tko_wins,
        "sub_wins": sub_wins,
        "dec_wins": dec_wins,
        "other_wins": other_wins,
        "ko_tko_losses": ko_tko_losses,
        "sub_losses": sub_losses,
        "dec_losses": dec_losses,
        "other_losses": other_losses,
        "ko_tko_win_fraction": fraction(ko_tko_wins, wins_total),
        "sub_win_fraction": fraction(sub_wins, wins_total),
        "dec_win_fraction": fraction(dec_wins, wins_total),
        "ko_tko_loss_fraction": fraction(ko_tko_losses, losses_total),
        "sub_loss_fraction": fraction(sub_losses, losses_total),
        "dec_loss_fraction": fraction(dec_losses, losses_total),
        "ko_tko_win_pct": pct(ko_tko_wins, wins_total),
        "sub_win_pct": pct(sub_wins, wins_total),
        "dec_win_pct": pct(dec_wins, wins_total),
        "ko_tko_loss_pct": pct(ko_tko_losses, losses_total),
        "sub_loss_pct": pct(sub_losses, losses_total),
        "dec_loss_pct": pct(dec_losses, losses_total),
        "finish_win_total": finish_win_total,
        "finish_win_fraction": fraction(finish_win_total, wins_total),
        "finish_win_pct": pct(finish_win_total, wins_total),
        "decision_win_fraction": fraction(dec_wins, wins_total),
        "decision_win_pct": pct(dec_wins, wins_total),
        "finish_loss_total": finish_loss_total,
        "finish_loss_fraction": fraction(finish_loss_total, losses_total),
        "finish_loss_pct": pct(finish_loss_total, losses_total),
        "last_5_results": ",".join(str(row.get("result", "")) for row in last_5),
        "last_5_methods": ",".join(str(row.get("method_group", "")) for row in last_5),
        "last_5_summary": ", ".join(format_last_5_summary_row(row) for row in last_5),
        "outcome_profile_status": status,
        "outcome_profile_error": full_error,
        "outcome_last_updated": timestamp,
        "source_url": fighter.get("fighter_profile_url", ""),
        "stats_records_ko_wins": stats_ko_wins,
        "stats_records_sub_wins": stats_sub_wins,
        "stats_records_first_round_finishes": stats_first_round_finishes,
        "outcome_method_source": outcome_method_source,
    }


def count_method(rows: List[Dict[str, object]], method_group: str) -> int:
    return len([row for row in rows if row.get("method_group") == method_group])


def merge_outcome_into_fighter(fighter: Dict[str, object], profile: Dict[str, object]) -> bool:
    changed = False
    for column in FIGHTERS_ALL_OUTCOME_COLUMNS:
        value = profile.get(column, "")
        if fighter.get(column, "") != value:
            fighter[column] = value
            changed = True
    return changed


def should_skip_fighter(fighter: Dict[str, object]) -> bool:
    if not SKIP_ALREADY_SCRAPED:
        return False
    return (
        str(fighter.get("outcome_profile_status", "")).lower() == "success"
        and bool(str(fighter.get("outcome_last_updated", "")).strip())
    )


def preserve_unscraped_rows(
    existing_rows: List[Dict[str, object]],
    refreshed_rows: List[Dict[str, object]],
    refreshed_slugs: Iterable[str],
) -> List[Dict[str, object]]:
    refreshed_slug_set = set(refreshed_slugs)
    preserved = [row for row in existing_rows if slug_key(row) not in refreshed_slug_set]
    return preserved + refreshed_rows


def log_debug_summary(
    fighter: Dict[str, object],
    stats_records: Dict[str, object],
    outcome_profile: Dict[str, object],
    real_fight_rows_found: int,
    invalid_rows_skipped: int,
    duplicate_rows_removed: int,
    invalid_examples: List[str],
) -> None:
    log(f"  Fighter: {fighter.get('fighter_name', '')}")
    log(f"  Record: {fighter.get('record', '')}")
    log(f"  Stats & Records KO wins: {stats_records.get('stats_records_ko_wins', '')}")
    log(f"  Stats & Records SUB wins: {stats_records.get('stats_records_sub_wins', '')}")
    log(f"  Derived DEC wins: {outcome_profile.get('dec_wins', '')}")
    log(f"  Real fight rows found: {real_fight_rows_found}")
    log(f"  Invalid rows skipped: {invalid_rows_skipped}")
    log(f"  Duplicate rows removed: {duplicate_rows_removed}")
    log(f"  Last 5 summary: {outcome_profile.get('last_5_summary', '')}")
    log(f"  Outcome method source: {outcome_profile.get('outcome_method_source', '')}")
    for example in invalid_examples[:3]:
        log(f"  Skipped example: {example}")


def append_scrape_log(
    existing_rows: List[Dict[str, object]],
    source_url: str,
    status: str,
    message: str,
    fighters_processed: int,
    fighters_updated: int,
    fighters_skipped: int,
    fight_rows_collected: int,
    errors_count: int,
    invalid_rows_skipped: int,
    duplicate_rows_removed: int,
) -> List[Dict[str, object]]:
    existing_rows.append(
        {
            "timestamp": current_timestamp(),
            "script_name": SCRIPT_NAME,
            "source_url": source_url,
            "status": status,
            "message": message,
            "fighters_processed": fighters_processed,
            "fighters_updated": fighters_updated,
            "fighters_skipped": fighters_skipped,
            "fight_rows_collected": fight_rows_collected,
            "errors_count": errors_count,
            "invalid_rows_skipped": invalid_rows_skipped,
            "duplicate_rows_removed": duplicate_rows_removed,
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

    fighters_columns = ensure_columns(fighters_columns, FIGHTERS_ALL_OUTCOME_COLUMNS)
    _, existing_history_rows = sheet_to_rows(workbook, "fighter_fight_history")
    _, existing_outcome_rows = sheet_to_rows(workbook, "fighter_outcome_profiles")
    scrape_log_existing_columns, scrape_log_rows = sheet_to_rows(workbook, "scrape_log")
    scrape_log_columns = ensure_columns(scrape_log_existing_columns, SCRAPE_LOG_NEW_COLUMNS)

    log(f"[OK] Loaded {len(fighters)} fighters.")

    fighters_to_scrape = fighters[:MAX_FIGHTERS_TO_SCRAPE] if MAX_FIGHTERS_TO_SCRAPE is not None else fighters
    refreshed_slugs: List[str] = []
    refreshed_history_rows: List[Dict[str, object]] = []
    refreshed_outcome_rows: List[Dict[str, object]] = []
    source_urls: List[str] = []
    processed = 0
    updated = 0
    skipped = 0
    errors = 0
    fight_rows_collected = 0
    invalid_rows_skipped_total = 0
    duplicate_rows_removed_total = 0
    timestamp = current_timestamp()

    session = requests.Session()
    session.headers.update(
        {
            "User-Agent": "OCTANT-V2-FighterFightHistoryScraper/1.0 respectful research scraper",
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        }
    )

    log("[2] Scraping fighter fight history pages...")
    for index, fighter in enumerate(fighters_to_scrape, start=1):
        total = len(fighters_to_scrape)
        fighter_name = str(fighter.get("fighter_name") or "Unknown Fighter")
        profile_url = str(fighter.get("fighter_profile_url") or "").strip()
        fighter_slug = slug_key(fighter)

        if not profile_url:
            skipped += 1
            refreshed_slugs.append(fighter_slug)
            outcome_profile = build_outcome_profile(
                fighter,
                [],
                {},
                "skipped",
                "Missing fighter_profile_url",
                timestamp,
            )
            refreshed_outcome_rows.append(outcome_profile)
            merge_outcome_into_fighter(fighter, outcome_profile)
            log(f"[{index}/{total}] {fighter_name} — WARN missing profile URL")
            continue

        if should_skip_fighter(fighter):
            skipped += 1
            log(f"[{index}/{total}] {fighter_name} — SKIP already scraped")
            continue

        processed += 1
        source_urls.append(profile_url)
        refreshed_slugs.append(fighter_slug)
        page_html, fetch_error = fetch_profile_page(session, profile_url)

        if not page_html:
            errors += 1
            outcome_profile = build_outcome_profile(
                fighter,
                [],
                {},
                "error",
                fetch_error or "Could not fetch page",
                timestamp,
            )
            refreshed_outcome_rows.append(outcome_profile)
            if merge_outcome_into_fighter(fighter, outcome_profile):
                updated += 1
            log(f"[{index}/{total}] {fighter_name} — ERROR could not fetch page")
            continue

        try:
            stats_records = parse_stats_records(page_html)
            page_html = collect_athlete_record_html(session, profile_url, page_html, fighter)
            fights, invalid_count, duplicate_count, invalid_examples = parse_fight_history(page_html, fighter)
            invalid_rows_skipped_total += invalid_count
            duplicate_rows_removed_total += duplicate_count
            if not fights:
                outcome_profile = build_outcome_profile(
                    fighter,
                    [],
                    stats_records,
                    "no_history_found",
                    "No UFC.com fight history found",
                    timestamp,
                )
                refreshed_outcome_rows.append(outcome_profile)
                if merge_outcome_into_fighter(fighter, outcome_profile):
                    updated += 1
                log(f"[{index}/{total}] {fighter_name} — WARN no history found")
                log_debug_summary(fighter, stats_records, outcome_profile, 0, invalid_count, duplicate_count, invalid_examples)
                continue

            history_rows = [build_history_row(fighter, fight, "success", "", timestamp) for fight in fights]
            outcome_profile = build_outcome_profile(fighter, history_rows, stats_records, "success", "", timestamp)
            refreshed_history_rows.extend(history_rows)
            refreshed_outcome_rows.append(outcome_profile)
            fight_rows_collected += len(history_rows)
            if merge_outcome_into_fighter(fighter, outcome_profile):
                updated += 1
            log(f"[{index}/{total}] {fighter_name} — OK fights: {len(history_rows)}")
            log_debug_summary(
                fighter,
                stats_records,
                outcome_profile,
                len(history_rows),
                invalid_count,
                duplicate_count,
                invalid_examples,
            )
        except Exception as exc:  # Keep one fighter failure from killing the run.
            errors += 1
            outcome_profile = build_outcome_profile(fighter, [], {}, "error", str(exc), timestamp)
            refreshed_outcome_rows.append(outcome_profile)
            if merge_outcome_into_fighter(fighter, outcome_profile):
                updated += 1
            log(f"[{index}/{total}] {fighter_name} — ERROR could not parse history")

    status = "success" if errors == 0 else "partial_success"
    message = "Fight history scrape complete." if errors == 0 else "Fight history scrape completed with errors."

    log("[3] Writing updated workbook...")
    backup_path = make_backup()
    final_history_rows = preserve_unscraped_rows(existing_history_rows, refreshed_history_rows, refreshed_slugs)
    final_outcome_rows = preserve_unscraped_rows(existing_outcome_rows, refreshed_outcome_rows, refreshed_slugs)
    final_history_rows.sort(
        key=lambda row: (
            str(row.get("fighter_name") or "").lower(),
            -parse_fight_date(row.get("fight_date", ""))[0].toordinal(),
        )
    )
    final_outcome_rows.sort(key=lambda row: str(row.get("fighter_name") or "").lower())

    scrape_log_rows = append_scrape_log(
        scrape_log_rows,
        "; ".join(source_urls[:5]) + ("; ..." if len(source_urls) > 5 else ""),
        status,
        message,
        processed,
        updated,
        skipped,
        fight_rows_collected,
        errors,
        invalid_rows_skipped_total,
        duplicate_rows_removed_total,
    )

    clear_and_write_sheet(workbook, "fighters_all", fighters, fighters_columns)
    clear_and_write_sheet(workbook, "fighter_fight_history", final_history_rows, FIGHT_HISTORY_COLUMNS)
    clear_and_write_sheet(workbook, "fighter_outcome_profiles", final_outcome_rows, OUTCOME_PROFILE_COLUMNS)
    clear_and_write_sheet(workbook, "scrape_log", scrape_log_rows, scrape_log_columns)

    workbook.save(FIGHTER_DATABASE_WORKBOOK_PATH)
    log(f"[OK] Backup saved: {backup_path.relative_to(PROJECT_ROOT)}")
    log(f"[OK] Updated {FIGHTER_DATABASE_WORKBOOK_PATH.relative_to(PROJECT_ROOT)}")
    log("")
    log("Summary:")
    log(f"fighters processed: {processed}")
    log(f"fighters updated: {updated}")
    log(f"fighters skipped: {skipped}")
    log(f"fight rows collected: {fight_rows_collected}")
    log(f"invalid rows skipped: {invalid_rows_skipped_total}")
    log(f"duplicate rows removed: {duplicate_rows_removed_total}")
    log(f"errors: {errors}")


if __name__ == "__main__":
    main()
