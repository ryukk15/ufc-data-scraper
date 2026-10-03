"""
OCTANT Live Results Collector — V2

UFC loads fight results dynamically via JavaScript, so raw HTML scraping
returns empty result fields. Instead, this script:

  1. Fetches each event page to extract the UFC internal event fmid.
  2. Calls the UFC live JSON API using that fmid.
  3. Reads real fight status (Upcoming / Live / Final) and result data
     (winner, method, round, time) directly from the API response.

Adds two new sheets to octant_data_hub.xlsx:
  event_status  — one row per event
  fight_results — one row per fight, results populated from the API

is_completed and fight_status are only set from real API data.
Run scraper.py first, then run this script.
"""

import json
import sys
import re
import socket
import unicodedata
from datetime import datetime
from html import unescape
from pathlib import Path
from pipeline_io import atomic_workbook_save
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill


# ---------------------------------------------------------------------------
# Paths and constants
# ---------------------------------------------------------------------------

PROJECT_ROOT = Path(__file__).resolve().parent.parent
OUTPUT_DIR = PROJECT_ROOT / "output"
WORKBOOK_FILE = OUTPUT_DIR / "octant_data_hub.xlsx"

# UFC's live data API — returns JSON with full fight card status and results
UFC_LIVE_API = "https://d29dxerjsp82wz.cloudfront.net/api/v3/event/live/{fmid}.json"

SOURCE_NAME = "UFC"
APPROVED_DEFAULT = "no"

# Cache file that stores event_id -> fmid mappings so we don't have to
# re-fetch each event page every run. Once a fmid is found it stays here.
FMID_CACHE_FILE = OUTPUT_DIR / "event_fmid_cache.json"


# ---------------------------------------------------------------------------
# Column definitions
# ---------------------------------------------------------------------------

EVENT_STATUS_COLUMNS = [
    "event_id",
    "event_name",
    "event_status",
    "current_fight_id",
    "current_fight_name",
    "completed_fights",
    "total_fights",
    "next_fight_id",
    "next_fight_name",
    "last_result",
    "source",
    "source_url",
    "last_updated",
    "approved",
]

FIGHT_RESULTS_COLUMNS = [
    "event_id",
    "fight_id",
    "fight_status",
    "fighter_a",
    "fighter_b",
    "winner",
    "loser",
    "result_method",
    "result_detail",
    "round_ended",
    "time_ended",
    "scheduled_order",
    "actual_order",
    "is_live",
    "is_completed",
    "source",
    "source_url",
    "last_updated",
    "approved",
]


# ---------------------------------------------------------------------------
# Utilities
# ---------------------------------------------------------------------------

def get_current_timestamp():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def clean_text(value):
    """Strip HTML tags, entities, and extra whitespace."""
    if value is None:
        return ""
    value = re.sub(r"<[^>]+>", " ", str(value))
    value = unescape(value)
    return re.sub(r"\s+", " ", value).strip()


def normalize_name(name):
    """
    Normalize a fighter name for matching between the scraper and the UFC API.

    Strips diacritics (é → e, ę → e, Á → a) so that names with accents in
    the scraper match the plain ASCII versions returned by the API.
    """
    name = str(name).lower().strip()
    name = unicodedata.normalize("NFKD", name).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", name)


def fetch_page_html(url):
    """Download a page and return its HTML as a string."""
    request = Request(
        url,
        headers={
            "User-Agent": (
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0 Safari/537.36"
            )
        },
    )
    with urlopen(request, timeout=30) as response:
        return response.read().decode("utf-8", errors="replace")


def fetch_json(url):
    """Download a URL and return the parsed JSON, or None on failure."""
    request = Request(
        url,
        headers={"User-Agent": "Mozilla/5.0"},
    )
    with urlopen(request, timeout=15) as response:
        return json.loads(response.read())


# ---------------------------------------------------------------------------
# Event status helper (date-based — used for event-level status row only)
# ---------------------------------------------------------------------------

def get_event_status_from_date(event_date_str):
    """
    Determine event status from its date string (YYYY-MM-DD).
    Used only for event_status rows. Fight-level completion
    comes exclusively from the API, never from this date check.
    """
    if not event_date_str:
        return "upcoming"
    try:
        event_date = datetime.strptime(str(event_date_str), "%Y-%m-%d").date()
        today = datetime.now().date()
        if event_date < today:
            return "completed"
        elif event_date == today:
            return "live"
        else:
            return "upcoming"
    except ValueError:
        return "upcoming"


# ---------------------------------------------------------------------------
# fmid cache — avoids re-fetching event pages on every run
# ---------------------------------------------------------------------------

def load_fmid_cache():
    """Load the fmid cache from disk. Returns an empty dict if it doesn't exist."""
    if FMID_CACHE_FILE.exists():
        try:
            return json.loads(FMID_CACHE_FILE.read_text())
        except (json.JSONDecodeError, OSError):
            return {}
    return {}


def save_fmid_cache(cache):
    """Save the fmid cache to disk."""
    FMID_CACHE_FILE.write_text(json.dumps(cache, indent=2))


# ---------------------------------------------------------------------------
# UFC API scraping
# ---------------------------------------------------------------------------

def get_event_fmid(event_id, event_url, fmid_cache):
    """
    Return the UFC internal event fmid for the given event.

    Checks the cache first. If not cached, fetches the event page and
    extracts the fmid from the Drupal settings block:  "event_fmid":"1310"

    Saves newly found fmids back to the cache for future runs.
    Returns the fmid string or None if not found.
    """
    # Use cached value if we already have it
    if event_id in fmid_cache:
        fmid = fmid_cache[event_id]
        print(f"  Using cached fmid: {fmid}")
        return fmid

    print(f"  Fetching event page to find fmid ...")
    try:
        html = fetch_page_html(event_url)
    except (HTTPError, URLError, TimeoutError, OSError, socket.timeout) as error:
        print(f"  Could not fetch event page: {error}")
        return None

    match = re.search(r'"event_fmid"\s*:\s*"(\d+)"', html)
    if match:
        fmid = match.group(1)
        fmid_cache[event_id] = fmid
        save_fmid_cache(fmid_cache)
        print(f"  Found and cached fmid: {fmid}")
        return fmid

    print("  Could not extract fmid from page.")
    return None


def build_result_detail(result_data):
    """
    Build a human-readable result detail string from the API's Result object.

    For submissions: e.g. "Rear Naked Choke From Back Control"
    For KO/TKO:     e.g. "Punches To Head"
    Falls back to empty string if no detail fields are populated.
    """
    parts = [
        result_data.get("EndingSubmission") or "",
        result_data.get("EndingPosition") or "",
        result_data.get("EndingStrike") or "",
        result_data.get("EndingTarget") or "",
    ]
    return " ".join(p for p in parts if p).strip()


def parse_api_results(api_data, event_fight_rows):
    """
    Parse the UFC live API JSON and return two things:

    fight_results — dict of fight_id -> result fields (only for Final fights)
    live_fight   — dict with the current live fight info, or None

    Uses normalized fighter names to match API fights to existing fight_ids.
    """
    event_detail = api_data.get("LiveEventDetail", {})
    api_fights = event_detail.get("FightCard", [])
    live_fight_api_id = event_detail.get("LiveFightId")

    # Build a normalized name-pair → fight_id lookup from the existing fight rows
    name_to_fight_id = {}
    fight_id_to_row = {}
    for fight in event_fight_rows:
        fa = normalize_name(fight.get("fighter_a", ""))
        fb = normalize_name(fight.get("fighter_b", ""))
        fid = fight.get("fight_id", "")
        if fa and fb and fid:
            name_to_fight_id[(fa, fb)] = fid
            name_to_fight_id[(fb, fa)] = fid
            fight_id_to_row[fid] = fight

    fight_results = {}
    live_fight = None

    for api_fight in api_fights:
        status = api_fight.get("Status", "")
        fighters = api_fight.get("Fighters", [])
        if len(fighters) < 2:
            continue

        # Build full names from the API
        fa_name = f"{fighters[0]['Name']['FirstName']} {fighters[0]['Name']['LastName']}"
        fb_name = f"{fighters[1]['Name']['FirstName']} {fighters[1]['Name']['LastName']}"

        # Match to an existing fight_id
        fa_norm = normalize_name(fa_name)
        fb_norm = normalize_name(fb_name)
        fight_id = (
            name_to_fight_id.get((fa_norm, fb_norm))
            or name_to_fight_id.get((fb_norm, fa_norm))
        )

        # Track the currently live fight for event_status
        if api_fight.get("FightId") == live_fight_api_id and fight_id:
            live_fight = {
                "fight_id": fight_id,
                "fight_name": f"{fa_name} vs {fb_name}",
            }

        # Only collect result data for finished fights
        if status != "Final":
            continue

        # Determine winner and loser from each fighter's outcome
        winner_name = ""
        loser_name = ""
        for fighter in fighters:
            full_name = f"{fighter['Name']['FirstName']} {fighter['Name']['LastName']}"
            outcome = fighter.get("Outcome", {}).get("Outcome", "")
            if outcome == "Win":
                winner_name = full_name
            elif outcome == "Loss":
                loser_name = full_name

        result_data = api_fight.get("Result", {})
        method = result_data.get("Method") or ""
        round_ended = str(result_data.get("EndingRound")) if result_data.get("EndingRound") else ""
        time_ended = result_data.get("EndingTime") or ""
        detail = build_result_detail(result_data)

        if fight_id:
            fight_results[fight_id] = {
                "winner": winner_name,
                "loser": loser_name,
                "result_method": method,
                "result_detail": detail,
                "round_ended": round_ended,
                "time_ended": time_ended,
            }
            print(f"    Result: {fa_name} vs {fb_name} → {winner_name} ({method} R{round_ended} {time_ended})")
        else:
            print(f"    Warning: no fight_id match for '{fa_name} vs {fb_name}'")

    return fight_results, live_fight


def scrape_event(event_id, event_url, event_fight_rows, fmid_cache):
    """
    Full pipeline for one event:
    1. Look up or fetch the event fmid (cached after first run).
    2. Call the UFC live JSON API.
    3. Parse and return results.

    Returns (fight_results dict, live_fight dict or None, api_event_status string or None).
    """
    fmid = get_event_fmid(event_id, event_url, fmid_cache)

    if not fmid:
        print("  Could not find event fmid — skipping API call.")
        return {}, None, None

    api_url = UFC_LIVE_API.format(fmid=fmid)
    print(f"  Calling API: {api_url}")

    try:
        api_data = fetch_json(api_url)
    except (HTTPError, URLError, TimeoutError) as error:
        print(f"  API call failed: {error}")
        return {}, None, None

    api_event_status = api_data.get("LiveEventDetail", {}).get("Status", "")
    fight_results, live_fight = parse_api_results(api_data, event_fight_rows)

    return fight_results, live_fight, api_event_status


# ---------------------------------------------------------------------------
# Row builders
# ---------------------------------------------------------------------------

def build_fight_results_rows(fight_rows, fights_by_event, all_results, live_fight_ids, last_updated):
    """
    Build one fight_results row per fight.

    scheduled_order is chronological fight-night order:
      1 = first fight of the evening, N = main event.

    The scraper assigns fight_order=1 to the main event (top of UFC listing),
    so we reverse it: scheduled_order = total - fight_order + 1

    fight_status and is_completed come only from the API (all_results dict).
    is_live is set only when the fight appears in live_fight_ids.
    """
    fights_per_event = {eid: len(fights) for eid, fights in fights_by_event.items()}
    rows = []

    for fight in fight_rows:
        event_id = fight.get("event_id", "")
        fight_id = fight.get("fight_id", "")
        fight_order = int(fight.get("fight_order", 0) or 0)
        total = fights_per_event.get(event_id, 0)

        scheduled_order = (total - fight_order + 1) if total > 0 and fight_order > 0 else fight_order

        result = all_results.get(fight_id)
        is_live_now = fight_id in live_fight_ids

        if result:
            fight_status = "completed"
            is_completed = "yes"
            is_live = "no"
            winner = result.get("winner", "")
            loser = result.get("loser", "")
            result_method = result.get("result_method", "")
            result_detail = result.get("result_detail", "")
            round_ended = result.get("round_ended", "")
            time_ended = result.get("time_ended", "")
        elif is_live_now:
            fight_status = "live"
            is_completed = "no"
            is_live = "yes"
            winner = loser = result_method = result_detail = round_ended = time_ended = ""
        else:
            fight_status = "upcoming"
            is_completed = "no"
            is_live = "no"
            winner = loser = result_method = result_detail = round_ended = time_ended = ""

        rows.append({
            "event_id": event_id,
            "fight_id": fight_id,
            "fight_status": fight_status,
            "fighter_a": fight.get("fighter_a", ""),
            "fighter_b": fight.get("fighter_b", ""),
            "winner": winner,
            "loser": loser,
            "result_method": result_method,
            "result_detail": result_detail,
            "round_ended": round_ended,
            "time_ended": time_ended,
            "scheduled_order": scheduled_order,
            "actual_order": scheduled_order,
            "is_live": is_live,
            "is_completed": is_completed,
            "source": SOURCE_NAME,
            "source_url": fight.get("source_url", ""),
            "last_updated": last_updated,
            "approved": APPROVED_DEFAULT,
        })

    return rows


def build_event_status_rows(
    event_rows,
    fights_by_event,
    completed_per_event,
    live_fight_per_event,
    api_status_per_event,
    last_updated,
):
    """
    Build one event_status row per event.

    event_status uses the API's status where available, falling back to date.
    completed_fights is the actual count of fights with scraped API results.
    current_fight and last_result are populated from live data where available.
    """
    rows = []

    for event in event_rows:
        event_id = event.get("event_id", "")
        event_name = event.get("event_name", "")
        event_date = event.get("event_date", "")
        source_url = event.get("source_url", "")

        event_fights = fights_by_event.get(event_id, [])
        total_fights = len(event_fights)
        completed_fights = completed_per_event.get(event_id, 0)

        # Use the API status if we got one, otherwise fall back to date-based
        api_status = api_status_per_event.get(event_id, "")
        if api_status == "Final":
            status = "completed"
        elif api_status == "Live":
            status = "live"
        elif api_status == "Upcoming":
            status = "upcoming"
        else:
            status = get_event_status_from_date(event_date)

        # Current live fight (if the event is live right now)
        live_info = live_fight_per_event.get(event_id)
        current_fight_id = live_info["fight_id"] if live_info else ""
        current_fight_name = live_info["fight_name"] if live_info else ""

        # Next fight placeholder for upcoming/live events — use main event
        next_fight_id = ""
        next_fight_name = ""
        if status != "completed" and event_fights:
            sorted_fights = sorted(
                event_fights,
                key=lambda f: int(f.get("fight_order", 0) or 0),
            )
            main_event = sorted_fights[0]
            next_fight_id = main_event.get("fight_id", "")
            fa = main_event.get("fighter_a", "")
            fb = main_event.get("fighter_b", "")
            if fa and fb:
                next_fight_name = f"{fa} vs {fb}"

        rows.append({
            "event_id": event_id,
            "event_name": event_name,
            "event_status": status,
            "current_fight_id": current_fight_id,
            "current_fight_name": current_fight_name,
            "completed_fights": completed_fights,
            "total_fights": total_fights,
            "next_fight_id": next_fight_id,
            "next_fight_name": next_fight_name,
            "last_result": "",
            "source": SOURCE_NAME,
            "source_url": source_url,
            "last_updated": last_updated,
            "approved": APPROVED_DEFAULT,
        })

    return rows


# ---------------------------------------------------------------------------
# Workbook helpers
# ---------------------------------------------------------------------------

def style_sheet(sheet):
    """Apply the same dark-header formatting used in scraper.py."""
    header_fill = PatternFill(start_color="1F2937", end_color="1F2937", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    for column_cells in sheet.columns:
        header = str(column_cells[0].value or "")
        max_length = len(header)
        for cell in column_cells[1:]:
            max_length = max(max_length, len(str(cell.value or "")))
        adjusted_width = min(max(max_length + 2, 12), 42)
        sheet.column_dimensions[column_cells[0].column_letter].width = adjusted_width


def add_or_replace_sheet(workbook, sheet_name, columns, rows):
    """Add a sheet, replacing it if it already exists."""
    if sheet_name in workbook.sheetnames:
        del workbook[sheet_name]
        print(f"  Replaced existing '{sheet_name}' sheet.")
    sheet = workbook.create_sheet(title=sheet_name)
    sheet.append(columns)
    for row in rows:
        sheet.append([row.get(col, "") for col in columns])
    style_sheet(sheet)


def read_sheet_as_dicts(workbook, sheet_name):
    """Read a worksheet and return its rows as a list of dicts."""
    if sheet_name not in workbook.sheetnames:
        print(f"  Warning: sheet '{sheet_name}' not found.")
        return []
    sheet = workbook[sheet_name]
    all_rows = list(sheet.iter_rows(values_only=True))
    if not all_rows:
        return []
    headers = [str(cell) if cell is not None else "" for cell in all_rows[0]]
    result = []
    for row in all_rows[1:]:
        row_dict = {headers[i]: (row[i] if i < len(row) else "") for i in range(len(headers))}
        result.append(row_dict)
    return result


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    """
    Run the OCTANT live results collector:

    1. Load octant_data_hub.xlsx.
    2. For each event: fetch the UFC page → get fmid → call live JSON API.
    3. Parse fight results (Final fights only) and current live fight.
    4. Build fight_results rows — is_completed only set from real API data.
    5. Build event_status rows with real completed fight counts and live info.
    6. Save both sheets.
    """
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    if not WORKBOOK_FILE.exists():
        print(f"Error: {WORKBOOK_FILE} not found. Run scraper.py first.")
        return 1

    print(f"Loading {WORKBOOK_FILE} ...")
    workbook = load_workbook(WORKBOOK_FILE)

    print("Reading 'events' sheet ...")
    event_rows = read_sheet_as_dicts(workbook, "events")

    print("Reading 'fights' sheet ...")
    fight_rows = read_sheet_as_dicts(workbook, "fights")

    if not event_rows:
        print("No events found. Run scraper.py first.")
        return 1

    print(f"  Found {len(event_rows)} event(s) and {len(fight_rows)} fight(s).\n")

    # Group fights by event_id
    fights_by_event = {}
    for fight in fight_rows:
        eid = fight.get("event_id", "")
        fights_by_event.setdefault(eid, []).append(fight)

    # Load the fmid cache (avoids re-fetching event pages on repeat runs)
    fmid_cache = load_fmid_cache()

    # Scrape each event via the UFC live API
    all_results = {}         # fight_id -> result dict
    live_fight_ids = set()   # fight_ids that are currently live
    live_fight_per_event = {}   # event_id -> { fight_id, fight_name }
    api_status_per_event = {}   # event_id -> API status string

    for event in event_rows:
        event_id = event.get("event_id", "")
        event_name = event.get("event_name", "")
        event_url = event.get("source_url", "")

        print(f"{event_name}")

        if not event_url:
            print("  No source URL — skipping.\n")
            continue

        fight_results, live_fight, api_event_status = scrape_event(
            event_id, event_url, fights_by_event.get(event_id, []), fmid_cache
        )

        all_results.update(fight_results)

        if live_fight:
            live_fight_ids.add(live_fight["fight_id"])
            live_fight_per_event[event_id] = live_fight

        if api_event_status:
            api_status_per_event[event_id] = api_event_status

        print()

    total_completed = len(all_results)
    total_live = len(live_fight_ids)
    print(f"Total completed fights found: {total_completed}")
    print(f"Total live fights right now:  {total_live}\n")

    last_updated = get_current_timestamp()

    # Build fight_results using only real API data for status/completion
    print("Building fight_results rows ...")
    fight_results_rows = build_fight_results_rows(
        fight_rows, fights_by_event, all_results, live_fight_ids, last_updated
    )

    # Count completed fights per event from the built rows
    completed_per_event = {}
    for row in fight_results_rows:
        if row["is_completed"] == "yes":
            completed_per_event[row["event_id"]] = completed_per_event.get(row["event_id"], 0) + 1

    # Build event_status rows
    print("Building event_status rows ...")
    event_status_rows = build_event_status_rows(
        event_rows,
        fights_by_event,
        completed_per_event,
        live_fight_per_event,
        api_status_per_event,
        last_updated,
    )

    print("\nWriting 'event_status' sheet ...")
    add_or_replace_sheet(workbook, "event_status", EVENT_STATUS_COLUMNS, event_status_rows)

    print("Writing 'fight_results' sheet ...")
    add_or_replace_sheet(workbook, "fight_results", FIGHT_RESULTS_COLUMNS, fight_results_rows)

    atomic_workbook_save(workbook, WORKBOOK_FILE)

    print(
        f"\nDone. {len(event_status_rows)} event_status row(s), "
        f"{len(fight_results_rows)} fight_results row(s) "
        f"({total_completed} completed, {total_live} live)."
    )
    print(f"Saved to {WORKBOOK_FILE}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
