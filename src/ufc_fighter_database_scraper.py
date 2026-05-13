#!/usr/bin/env python3
"""
OCTANT V2 UFC fighter database foundation.

This script collects current UFC rankings and the UFC athlete directory from
UFC.com only, then writes two separate XLSX workbooks:

- output/ufc_rankings_hub.xlsx
- output/ufc_fighter_database.xlsx

It intentionally does not touch the V1 fight card scraper, odds collector,
Style Clash workflow, or frontend.
"""

from __future__ import annotations

import html
import re
import time
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple
from urllib.parse import urljoin

import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


BASE_URL = "https://www.ufc.com"
RANKINGS_URL = "https://www.ufc.com/rankings"
ATHLETES_URL = "https://www.ufc.com/athletes/all"
ACTIVE_ATHLETES_URL = "https://www.ufc.com/athletes/all?filters%5B0%5D=status%3A23"
SCRIPT_NAME = "ufc_fighter_database_scraper.py"
REQUEST_DELAY_SECONDS = 1.25
REQUEST_TIMEOUT_SECONDS = 30
MAX_ATHLETE_PAGES = 500

PROJECT_ROOT = Path(__file__).resolve().parents[1]
OUTPUT_DIR = PROJECT_ROOT / "output"
RANKINGS_WORKBOOK_PATH = OUTPUT_DIR / "ufc_rankings_hub.xlsx"
FIGHTER_DATABASE_WORKBOOK_PATH = OUTPUT_DIR / "ufc_fighter_database.xlsx"


RANKINGS_COLUMNS = [
    "division",
    "rank_order",
    "rank_label",
    "fighter_name",
    "fighter_slug",
    "fighter_profile_url",
    "champion_status",
    "movement",
    "last_updated",
    "source_url",
]

FIGHTERS_COLUMNS = [
    "fighter_id",
    "fighter_name",
    "fighter_slug",
    "nickname",
    "division",
    "status",
    "rank_label",
    "is_ranked",
    "is_champion",
    "fighter_profile_url",
    "image_url",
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
    "last_updated",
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
]


DIVISION_SHEET_NAMES = {
    "Men's Pound-for-Pound": "mens_pound_for_pound",
    "Women's Pound-for-Pound": "womens_pound_for_pound",
    "Flyweight": "flyweight",
    "Bantamweight": "bantamweight",
    "Featherweight": "featherweight",
    "Lightweight": "lightweight",
    "Welterweight": "welterweight",
    "Middleweight": "middleweight",
    "Light Heavyweight": "light_heavyweight",
    "Heavyweight": "heavyweight",
    "Women's Strawweight": "womens_strawweight",
    "Women's Flyweight": "womens_flyweight",
    "Women's Bantamweight": "womens_bantamweight",
}


@dataclass
class ScrapeLogEntry:
    timestamp: str
    script_name: str
    source_url: str
    status: str
    message: str
    fighters_found: int = 0
    ranked_fighters_found: int = 0
    errors_count: int = 0

    def as_row(self) -> Dict[str, object]:
        return {
            "timestamp": self.timestamp,
            "script_name": self.script_name,
            "source_url": self.source_url,
            "status": self.status,
            "message": self.message,
            "fighters_found": self.fighters_found,
            "ranked_fighters_found": self.ranked_fighters_found,
            "errors_count": self.errors_count,
        }


def log(message: str) -> None:
    print(message, flush=True)


def current_timestamp() -> str:
    return datetime.now().isoformat(timespec="seconds")


def clean_text(value: str) -> str:
    value = html.unescape(value or "")
    value = re.sub(r"<[^>]+>", " ", value)
    value = re.sub(r"\s+", " ", value)
    return value.strip()


def normalize_fighter_name(name: str) -> str:
    normalized = unicodedata.normalize("NFKD", html.unescape(name or ""))
    normalized = "".join(char for char in normalized if not unicodedata.combining(char))
    normalized = normalized.lower().replace("’", "'")
    normalized = re.sub(r"[^a-z0-9]+", " ", normalized)
    return re.sub(r"\s+", " ", normalized).strip()


def make_fighter_slug(value: str) -> str:
    value = html.unescape(value or "").strip()
    if "/athlete/" in value:
        return value.rstrip("/").split("/athlete/")[-1].split("?")[0]

    normalized = unicodedata.normalize("NFKD", value)
    normalized = "".join(char for char in normalized if not unicodedata.combining(char))
    normalized = normalized.lower().replace("'", "")
    normalized = re.sub(r"[^a-z0-9]+", "-", normalized)
    return normalized.strip("-")


def make_absolute_url(url: str) -> str:
    if not url:
        return ""
    return urljoin(BASE_URL, html.unescape(url))


def fetch_url(session: requests.Session, url: str, page_label: str = "") -> Optional[str]:
    label = f" {page_label}" if page_label else ""
    try:
        response = session.get(url, timeout=REQUEST_TIMEOUT_SECONDS)
        response.raise_for_status()
        time.sleep(REQUEST_DELAY_SECONDS)
        return response.text
    except requests.RequestException as exc:
        log(f"[WARN] Request failed{label}: {url} ({exc})")
        return None


def fetch_rankings(session: requests.Session) -> str:
    log("[1/5] Fetching UFC rankings...")
    page_html = fetch_url(session, RANKINGS_URL)
    if not page_html:
        raise RuntimeError("Could not fetch UFC rankings page.")
    return page_html


def parse_rankings(page_html: str, timestamp: str) -> Dict[str, List[Dict[str, object]]]:
    rankings_by_division: Dict[str, List[Dict[str, object]]] = {}
    grouping_pattern = re.compile(
        r'<div class="view-grouping">\s*'
        r'<div class="view-grouping-header">(.*?)</div>\s*'
        r'<div class="view-grouping-content">(.*?)</table>\s*</div>\s*</div>',
        re.DOTALL,
    )

    for header_html, content_html in grouping_pattern.findall(page_html):
        division = clean_text(re.sub(r"<span>.*?</span>", "", header_html, flags=re.DOTALL))
        if not division:
            continue

        rows: List[Dict[str, object]] = []
        champion_match = re.search(
            r'rankings--athlete--champion.*?<h5><a href="([^"]+)".*?>(.*?)</a></h5>',
            content_html,
            re.DOTALL,
        )
        if champion_match:
            profile_path, fighter_name_html = champion_match.groups()
            profile_url = make_absolute_url(profile_path)
            rows.append(
                {
                    "division": division,
                    "rank_order": 0,
                    "rank_label": "Champion",
                    "fighter_name": clean_text(fighter_name_html),
                    "fighter_slug": make_fighter_slug(profile_url),
                    "fighter_profile_url": profile_url,
                    "champion_status": "Champion",
                    "movement": "",
                    "last_updated": timestamp,
                    "source_url": RANKINGS_URL,
                }
            )

        table_rows = re.findall(r"<tr>(.*?)</tr>", content_html, flags=re.DOTALL)
        for table_row in table_rows:
            rank_match = re.search(
                r'views-field-weight-class-rank">\s*([^<]+?)\s*</td>',
                table_row,
                re.DOTALL,
            )
            fighter_match = re.search(
                r'views-field-title"><a href="([^"]+)".*?>(.*?)</a>',
                table_row,
                re.DOTALL,
            )
            movement_match = re.search(
                r'views-field-weight-class-rank-change">(.*?)</td>',
                table_row,
                re.DOTALL,
            )
            if not rank_match or not fighter_match:
                continue

            rank_label = clean_text(rank_match.group(1))
            try:
                rank_order = int(rank_label)
            except ValueError:
                rank_order = ""

            profile_path, fighter_name_html = fighter_match.groups()
            profile_url = make_absolute_url(profile_path)
            movement = clean_text(movement_match.group(1)) if movement_match else ""

            rows.append(
                {
                    "division": division,
                    "rank_order": rank_order,
                    "rank_label": rank_label,
                    "fighter_name": clean_text(fighter_name_html),
                    "fighter_slug": make_fighter_slug(profile_url),
                    "fighter_profile_url": profile_url,
                    "champion_status": "",
                    "movement": movement,
                    "last_updated": timestamp,
                    "source_url": RANKINGS_URL,
                }
            )

        if rows:
            rankings_by_division[division] = rows

    log(f"[OK] Rankings collected: {len(rankings_by_division)} divisions")
    return rankings_by_division


def fetch_all_athletes(session: requests.Session) -> List[Tuple[str, str]]:
    log("[2/5] Fetching UFC active athlete directory...")
    pages: List[Tuple[str, str]] = []

    for page_number in range(MAX_ATHLETE_PAGES):
        page_separator = "&" if "?" in ACTIVE_ATHLETES_URL else "?"
        url = ACTIVE_ATHLETES_URL if page_number == 0 else f"{ACTIVE_ATHLETES_URL}{page_separator}page={page_number}"
        page_html = fetch_url(session, url, page_label=f"athletes page {page_number}")
        if not page_html:
            break

        pages.append((url, page_html))
        page_fighter_count = len(re.findall(r'class="node node--type-athlete', page_html))
        log(f"[OK] Active athlete page {page_number} collected: {page_fighter_count} cards")
        has_next_page = re.search(r'rel="next"[^>]*>\s*Load More\s*</a>', page_html, re.DOTALL)
        if not has_next_page:
            break

    return pages


def parse_athlete_directory(pages: Iterable[Tuple[str, str]], timestamp: str) -> List[Dict[str, object]]:
    fighters_by_key: Dict[str, Dict[str, object]] = {}

    card_pattern = re.compile(
        r'<div class="node node--type-athlete.*?</article>\s*</div>|'
        r'<div class="node node--type-athlete.*?(?=<div class="node node--type-athlete|<ul class="js-pager__items|</main>)',
        re.DOTALL,
    )

    for page_url, page_html in pages:
        cards = card_pattern.findall(page_html)
        for card_html in cards:
            profile_matches = re.findall(r'href="(/athlete/[^"]+)"', card_html)
            profile_path = profile_matches[-1] if profile_matches else ""
            if not profile_path:
                continue

            profile_url = make_absolute_url(profile_path)
            slug = make_fighter_slug(profile_url)
            fighter_name = extract_first_class_text(card_html, "c-listing-athlete__name")
            nickname = extract_first_class_text(card_html, "c-listing-athlete__nickname")
            division = extract_first_class_text(card_html, "c-listing-athlete__title")
            record = extract_first_class_text(card_html, "c-listing-athlete__record")
            image_url = extract_first_image_url(card_html)
            wins, losses, draws = parse_record(record)

            key = slug or profile_url
            fighters_by_key[key] = {
                "fighter_id": slug,
                "fighter_name": fighter_name,
                "fighter_slug": slug,
                "nickname": nickname,
                "division": division,
                "status": "Active",
                "rank_label": "",
                "is_ranked": False,
                "is_champion": False,
                "fighter_profile_url": profile_url,
                "image_url": image_url,
                "country": "",
                "record": record,
                "wins": wins,
                "losses": losses,
                "draws": draws,
                "height": "",
                "weight": "",
                "reach": "",
                "stance": "",
                "age": "",
                "last_updated": timestamp,
                "source_url": page_url,
            }

    fighters = sorted(fighters_by_key.values(), key=lambda row: normalize_fighter_name(str(row["fighter_name"])))
    log(f"[OK] Fighters collected: {len(fighters):,}")
    return fighters


def extract_first_class_text(card_html: str, class_name: str) -> str:
    match = re.search(
        rf'<[^>]+class="[^"]*{re.escape(class_name)}[^"]*"[^>]*>(.*?)</[^>]+>',
        card_html,
        re.DOTALL,
    )
    return clean_text(match.group(1)) if match else ""


def extract_first_image_url(card_html: str) -> str:
    matches = re.findall(r'<img[^>]+src="([^"]+)"', card_html)
    if not matches:
        return ""

    for image_url in matches:
        if "no-profile-image" not in image_url:
            return make_absolute_url(image_url)
    return make_absolute_url(matches[0])


def parse_record(record: str) -> Tuple[object, object, object]:
    match = re.search(r"(\d+)\s*-\s*(\d+)\s*-\s*(\d+)", record or "")
    if not match:
        return "", "", ""
    return tuple(int(value) for value in match.groups())


def flatten_rankings(rankings_by_division: Dict[str, List[Dict[str, object]]]) -> List[Dict[str, object]]:
    return [row for rows in rankings_by_division.values() for row in rows]


def merge_rankings_into_fighter_database(
    fighters: List[Dict[str, object]],
    rankings_by_division: Dict[str, List[Dict[str, object]]],
    timestamp: str,
) -> Tuple[List[Dict[str, object]], int, List[Dict[str, object]]]:
    log("[3/5] Matching rankings to fighter database...")

    by_slug = {str(row["fighter_slug"]): row for row in fighters if row.get("fighter_slug")}
    by_name = {normalize_fighter_name(str(row["fighter_name"])): row for row in fighters if row.get("fighter_name")}

    matched = 0
    unmatched_rankings: List[Dict[str, object]] = []

    for ranking in flatten_rankings(rankings_by_division):
        slug = str(ranking.get("fighter_slug", ""))
        normalized_name = normalize_fighter_name(str(ranking.get("fighter_name", "")))
        fighter = by_slug.get(slug) or by_name.get(normalized_name)

        if not fighter:
            unmatched_rankings.append(ranking)
            continue

        fighter["rank_label"] = ranking["rank_label"]
        fighter["is_ranked"] = True
        fighter["is_champion"] = ranking["rank_label"] == "Champion"
        matched += 1

    log(f"[OK] Ranked fighters matched: {matched}")
    if unmatched_rankings:
        log(f"[WARN] Ranked fighters unmatched: {len(unmatched_rankings)}")
    else:
        log("[OK] Ranked fighters unmatched: 0")

    for ranking in unmatched_rankings:
        log(f"[WARN] Ranked fighter not found in directory: {ranking['fighter_name']} ({ranking['division']})")

    return fighters, matched, unmatched_rankings


def write_rankings_workbook(rankings_by_division: Dict[str, List[Dict[str, object]]]) -> None:
    log(f"[4/5] Writing {RANKINGS_WORKBOOK_PATH.relative_to(PROJECT_ROOT)}...")
    workbook = Workbook()
    workbook.remove(workbook.active)

    for division, rows in rankings_by_division.items():
        sheet_name = DIVISION_SHEET_NAMES.get(division, safe_sheet_name(division))
        worksheet = workbook.create_sheet(sheet_name)
        write_rows_to_sheet(worksheet, rows, RANKINGS_COLUMNS)

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    workbook.save(RANKINGS_WORKBOOK_PATH)
    log("[OK] Rankings workbook saved.")


def write_fighter_database_workbook(
    fighters: List[Dict[str, object]],
    scrape_log_rows: List[Dict[str, object]],
) -> None:
    log(f"[5/5] Writing {FIGHTER_DATABASE_WORKBOOK_PATH.relative_to(PROJECT_ROOT)}...")
    workbook = Workbook()
    workbook.remove(workbook.active)

    fighters_all = workbook.create_sheet("fighters_all")
    write_rows_to_sheet(fighters_all, fighters, FIGHTERS_COLUMNS)

    fighters_by_division = workbook.create_sheet("fighters_by_division")
    sorted_fighters = sorted(
        fighters,
        key=lambda row: (
            str(row.get("division") or "zzzz").lower(),
            not bool(row.get("is_ranked")),
            rank_sort_value(row.get("rank_label")),
            normalize_fighter_name(str(row.get("fighter_name", ""))),
        ),
    )
    write_rows_to_sheet(fighters_by_division, sorted_fighters, FIGHTERS_COLUMNS)

    scrape_log = workbook.create_sheet("scrape_log")
    write_rows_to_sheet(scrape_log, scrape_log_rows, SCRAPE_LOG_COLUMNS)

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    workbook.save(FIGHTER_DATABASE_WORKBOOK_PATH)
    log("[OK] Fighter database workbook saved.")


def write_scrape_log(
    timestamp: str,
    status: str,
    message: str,
    fighters_found: int,
    ranked_fighters_found: int,
    errors_count: int,
    extra_rows: Optional[List[ScrapeLogEntry]] = None,
) -> List[Dict[str, object]]:
    rows = [
        ScrapeLogEntry(
            timestamp=timestamp,
            script_name=SCRIPT_NAME,
            source_url=f"{RANKINGS_URL}; {ACTIVE_ATHLETES_URL}",
            status=status,
            message=message,
            fighters_found=fighters_found,
            ranked_fighters_found=ranked_fighters_found,
            errors_count=errors_count,
        )
    ]
    if extra_rows:
        rows.extend(extra_rows)
    return [row.as_row() for row in rows]


def write_rows_to_sheet(worksheet, rows: List[Dict[str, object]], columns: List[str]) -> None:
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
        worksheet.column_dimensions[column_letter].width = min(max(max_length + 2, 12), 55)


def safe_sheet_name(name: str) -> str:
    name = html.unescape(name).lower().replace("'", "")
    name = re.sub(r"[^a-z0-9]+", "_", name).strip("_")
    return name[:31] or "division"


def rank_sort_value(rank_label: object) -> int:
    if rank_label == "Champion":
        return 0
    try:
        return int(str(rank_label))
    except (TypeError, ValueError):
        return 999


def build_session() -> requests.Session:
    session = requests.Session()
    session.headers.update(
        {
            "User-Agent": "OCTANT-V2-Fighter-Database/1.0 (respectful research scraper)",
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        }
    )
    return session


def main() -> None:
    timestamp = current_timestamp()
    errors_count = 0
    scrape_log_extra_rows: List[ScrapeLogEntry] = []

    session = build_session()

    try:
        rankings_html = fetch_rankings(session)
        rankings_by_division = parse_rankings(rankings_html, timestamp)
    except Exception as exc:
        errors_count += 1
        raise RuntimeError(f"Rankings scrape failed: {exc}") from exc

    try:
        athlete_pages = fetch_all_athletes(session)
        fighters = parse_athlete_directory(athlete_pages, timestamp)
    except Exception as exc:
        errors_count += 1
        raise RuntimeError(f"Athlete directory scrape failed: {exc}") from exc

    fighters, matched_ranked_count, unmatched_rankings = merge_rankings_into_fighter_database(
        fighters=fighters,
        rankings_by_division=rankings_by_division,
        timestamp=timestamp,
    )

    for ranking in unmatched_rankings:
        errors_count += 1
        scrape_log_extra_rows.append(
            ScrapeLogEntry(
                timestamp=timestamp,
                script_name=SCRIPT_NAME,
                source_url=RANKINGS_URL,
                status="WARN",
                message=f"Ranked fighter not found in athlete directory: {ranking['fighter_name']} ({ranking['division']})",
                fighters_found=len(fighters),
                ranked_fighters_found=matched_ranked_count,
                errors_count=errors_count,
            )
        )

    ranked_rows_count = len(flatten_rankings(rankings_by_division))
    status = "OK" if errors_count == 0 else "WARN"
    message = (
        f"Collected {len(fighters):,} fighters and {ranked_rows_count:,} ranking rows. "
        f"Matched {matched_ranked_count:,} ranked rows into fighter database."
    )
    scrape_log_rows = write_scrape_log(
        timestamp=timestamp,
        status=status,
        message=message,
        fighters_found=len(fighters),
        ranked_fighters_found=matched_ranked_count,
        errors_count=errors_count,
        extra_rows=scrape_log_extra_rows,
    )

    write_rankings_workbook(rankings_by_division)
    write_fighter_database_workbook(fighters, scrape_log_rows)


if __name__ == "__main__":
    main()
