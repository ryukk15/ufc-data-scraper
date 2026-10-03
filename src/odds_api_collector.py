"""
OCTANT Odds API Collector — V2

Uses octant_data_hub.xlsx as the source of truth for UFC events and fights.
Pulls all MMA odds from The Odds API, then filters down to only the fights
that exist in the OCTANT data — ignoring every non-UFC or unrecognised fight.

Output: sportsbook_odds_hub.xlsx
  One sheet per sportsbook per UFC event, e.g.:
    dk_fn_allen_costa
    fd_fn_allen_costa
    b365_fn_allen_costa

Every UFC fight appears in every sheet. If a sportsbook has no line yet the
odds columns show "TBD" and match_status explains why.
"""

import json
import sys
import re
import unicodedata
import os
from difflib import SequenceMatcher
from datetime import datetime, timezone
from pathlib import Path
from pipeline_io import atomic_workbook_save
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen
from urllib.parse import urlencode
try:
    from zoneinfo import ZoneInfo
except ImportError:
    ZoneInfo = None

from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill


# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------

PROJECT_ROOT   = Path(__file__).resolve().parent.parent
OUTPUT_DIR     = PROJECT_ROOT / "output"
OCTANT_HUB     = OUTPUT_DIR / "octant_data_hub.xlsx"
ODDS_HUB       = OUTPUT_DIR / "sportsbook_odds_hub.xlsx"
ODDS_CHART_HUB = OUTPUT_DIR / "sportsbook_odds_hub_chart.xlsx"
ENV_FILE       = PROJECT_ROOT / ".env"


# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------

SPORT_KEY   = "mma_mixed_martial_arts"
REGION      = "us"
MARKET      = "h2h"
ODDS_FORMAT = "american"

# API key → display name mapping
SPORTSBOOKS = {
    "draftkings": "DraftKings",
    "fanduel":    "FanDuel",
    "bet365":     "Bet365",
}

# Short prefix used in sheet name construction (must leave room for event slug)
BOOK_PREFIX = {
    "draftkings": "dk_",
    "fanduel":    "fd_",
    "bet365":     "b365_",
}

# Sheet columns in output order
COLUMNS = [
    "event_id",
    "event_name",
    "fight_id",
    "fight_name",
    "commence_time",
    "sportsbook",
    "fighter_a",
    "fighter_a_odds",
    "fighter_b",
    "fighter_b_odds",
    "market_type",
    "api_event_id",
    "match_status",
    "last_updated",
]

HISTORY_SHEET = "odds_history"
HISTORY_COLUMNS = [
    "snapshot_id",
    "snapshot_time_utc",
    "snapshot_time_local",
    "event_id",
    "event_name",
    "event_date",
    "fight_id",
    "fight_name",
    "sportsbook",
    "market_type",
    "fighter_name",
    "opponent_name",
    "odds",
    "odds_format",
    "api_event_id",
    "api_bookmaker_key",
    "api_bookmaker_title",
    "api_market_key",
    "api_outcome_name",
    "source",
    "last_updated",
]

# Workbook styling (matches all other OCTANT workbooks)
COLOR_HEADER_BG   = "1F2937"
COLOR_HEADER_TEXT = "FFFFFF"

# match_status → row fill color
STATUS_FILLS = {
    "matched":      "F0FDF4",   # light green — has odds
    "no_odds":      "FFFBEB",   # light amber — fight exists, book has no line yet
    "book_missing": "F1F5F9",   # light slate — sportsbook not returned by API at all
}

# Alternating second-row fill (when status fill is the primary)
ALT_FILL = "FFFFFF"


# ---------------------------------------------------------------------------
# Setup helpers
# ---------------------------------------------------------------------------

def ensure_env_file():
    if not ENV_FILE.exists():
        ENV_FILE.write_text("ODDS_API_KEY=your_key_here\n")
        print(f"Created {ENV_FILE} — set your API key before running.")


def load_api_key():
    load_dotenv(ENV_FILE)
    key = os.getenv("ODDS_API_KEY", "").strip()
    if not key or key == "your_key_here":
        print(f"Error: ODDS_API_KEY not set in {ENV_FILE}")
        return None
    return key


def get_timestamp():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def get_snapshot_times():
    """
    Return one UTC timestamp and one local timestamp for this collector run.

    Schedule note for later automation:
      normal              → once per day at noon
      one day before card → every 6 hours
      fight day           → every hour

    This script still only runs when manually triggered. Cron/systemd/server
    automation can call it later using that schedule.
    """
    now_utc = datetime.now(timezone.utc).replace(microsecond=0)
    snapshot_time_utc = now_utc.isoformat().replace("+00:00", "Z")

    if ZoneInfo:
        local_dt = now_utc.astimezone(ZoneInfo("America/New_York"))
        snapshot_time_local = local_dt.strftime("%Y-%m-%d %H:%M:%S %Z")
    else:
        snapshot_time_local = datetime.now().strftime("%Y-%m-%d %H:%M:%S local")

    return snapshot_time_utc, snapshot_time_local


def safe_id_part(value):
    """Lowercase a value and replace spaces/special characters with underscores."""
    text = normalise(value).replace(" ", "_")
    return re.sub(r"_+", "_", text).strip("_")


def make_snapshot_id(snapshot_time_utc, fight_id, sportsbook, market_type, fighter_name):
    raw = f"{snapshot_time_utc}_{fight_id}_{sportsbook}_{market_type}_{fighter_name}"
    return safe_id_part(raw)


def is_real_odds(value):
    text = str(value or "").strip()
    if not text or text.upper() == "TBD":
        return False
    try:
        float(text)
        return True
    except ValueError:
        return False


# ---------------------------------------------------------------------------
# Fighter name normalisation
# Used for fuzzy matching between OCTANT names and API names.
# Strips accents, punctuation, and collapses whitespace so that
# "Joel Álvarez" and "Joel Alvarez" match, and "Tim Cuamba" matches
# "Timothy Cuamba" does NOT match (different first names are intentional —
# we want precision, not over-fuzzy matching).
# ---------------------------------------------------------------------------

def normalise(name):
    """
    Lowercase, strip diacritics, remove non-alphanumeric characters,
    and collapse whitespace. Used for fighter name matching only.
    """
    name = str(name or "").lower().strip()
    # Strip diacritics (é→e, ę→e, Á→a, etc.)
    name = unicodedata.normalize("NFKD", name).encode("ascii", "ignore").decode("ascii")
    # Remove punctuation (apostrophes, hyphens in names like "O'Malley")
    name = re.sub(r"[^a-z0-9 ]", "", name)
    return re.sub(r"\s+", " ", name).strip()


# Known sportsbook/UFC naming differences.
#
# Keep this list small and explicit. It is only used when the UFC workbook
# has a slightly different fighter spelling/name than the sportsbook API.
FIGHTER_NAME_ALIASES = {
    "benardo sopaj": ["bernardo sopaj"],
    "timmy cuamba": ["timothy cuamba", "tim cuamba"],
    "nicolas dalby": ["nicholas dalby"],
}


def fighter_name_variants(name):
    """
    Return safe matching variants for one fighter name.

    Example:
      UFC workbook: Benardo Sopaj
      sportsbook API: Bernardo Sopaj

    The exact normalized name is always first, then explicit aliases.
    """
    base = normalise(name)
    variants = [base]

    for alias in FIGHTER_NAME_ALIASES.get(base, []):
        normalized_alias = normalise(alias)
        if normalized_alias and normalized_alias not in variants:
            variants.append(normalized_alias)

    # Also allow reverse alias matching if the API has the shorter/alternate
    # form and the workbook has the canonical form.
    for canonical, aliases in FIGHTER_NAME_ALIASES.items():
        normalized_aliases = [normalise(alias) for alias in aliases]
        if base in normalized_aliases and canonical not in variants:
            variants.append(canonical)

    return variants


def fighter_pair_keys(fighter_a, fighter_b):
    """Build all safe alias pair keys for two fighters."""
    keys = []
    for variant_a in fighter_name_variants(fighter_a):
        for variant_b in fighter_name_variants(fighter_b):
            key = frozenset({variant_a, variant_b})
            if len(key) == 2 and key not in keys:
                keys.append(key)
    return keys


def likely_same_fighter(octant_name, api_name):
    """
    Conservative fuzzy name check used only after exact/alias matching fails.

    It requires the same last name and a close full-name score. This catches
    small spelling drift without matching unrelated fighters.
    """
    octant_norm = normalise(octant_name)
    api_norm = normalise(api_name)

    if not octant_norm or not api_norm:
        return False

    octant_parts = octant_norm.split()
    api_parts = api_norm.split()

    if not octant_parts or not api_parts or octant_parts[-1] != api_parts[-1]:
        return False

    return SequenceMatcher(None, octant_norm, api_norm).ratio() >= 0.86


def find_outcome_for_fighter(fighter_name, api_odds_map):
    """
    Find a sportsbook outcome for an OCTANT fighter.

    Priority:
      1. Exact normalized match
      2. Explicit alias match
      3. Conservative same-last-name fuzzy match
    """
    for variant in fighter_name_variants(fighter_name):
        if variant in api_odds_map:
            return api_odds_map[variant]

    candidates = [
        outcome
        for api_name, outcome in api_odds_map.items()
        if likely_same_fighter(fighter_name, api_name)
    ]

    if len(candidates) == 1:
        return candidates[0]

    return {}


# ---------------------------------------------------------------------------
# Load UFC source data from octant_data_hub.xlsx
# ---------------------------------------------------------------------------

def read_sheet(workbook, sheet_name):
    """Read a sheet and return a list of row dicts."""
    if sheet_name not in workbook.sheetnames:
        return []
    sheet = workbook[sheet_name]
    rows = list(sheet.iter_rows(values_only=True))
    if not rows:
        return []
    headers = [str(h or "") for h in rows[0]]
    return [dict(zip(headers, row)) for row in rows[1:]]


def load_octant_data():
    """
    Load events and fights from octant_data_hub.xlsx.

    Returns:
      events_by_id  — dict  event_id -> event row dict
      fights        — list  of fight row dicts (each has event_id, fight_id, fighter_a, fighter_b)
    """
    if not OCTANT_HUB.exists():
        print(f"Error: {OCTANT_HUB} not found. Run scraper.py first.")
        return {}, []

    wb = load_workbook(OCTANT_HUB, read_only=True, data_only=True)
    events_rows = read_sheet(wb, "events")
    fights_rows = read_sheet(wb, "fights")
    wb.close()

    events_by_id = {str(r.get("event_id", "")): r for r in events_rows if r.get("event_id")}
    fights = [r for r in fights_rows if r.get("fight_id") and r.get("fighter_a") and r.get("fighter_b")]

    return events_by_id, fights


def get_event_name(event_row):
    """
    Read the event name defensively.

    Older/current workbooks should use event_name. If a malformed header slips
    in, this keeps the odds collector from writing blank event names.
    """
    return (
        str(event_row.get("event_name", "") or "").strip()
        or str(event_row.get("name", "") or "").strip()
        or str(event_row.get("title", "") or "").strip()
        or str(event_row.get("`", "") or "").strip()
        or str(event_row.get("event_id", "") or "").strip()
    )


# ---------------------------------------------------------------------------
# API call
# ---------------------------------------------------------------------------

def fetch_odds(api_key):
    """
    Request all MMA h2h odds from The Odds API.
    Returns (list_of_events, response_headers) or (None, {}) on failure.
    """
    params = urlencode({
        "apiKey":     api_key,
        "regions":    REGION,
        "markets":    MARKET,
        "oddsFormat": ODDS_FORMAT,
        # Request only our three target books so we don't burn extra credits
        "bookmakers": ",".join(SPORTSBOOKS.keys()),
    })
    url = f"https://api.the-odds-api.com/v4/sports/{SPORT_KEY}/odds/?{params}"
    # Never log the real key
    print(f"  Calling: .../{SPORT_KEY}/odds/?apiKey=***&regions={REGION}&markets={MARKET}")

    try:
        req = Request(url, headers={"User-Agent": "OCTANT/1.0"})
        with urlopen(req, timeout=20) as resp:
            return json.loads(resp.read()), dict(resp.headers)
    except HTTPError as e:
        print(f"  API HTTP {e.code}: {e.read().decode('utf-8', errors='replace')}")
        return None, {}
    except (URLError, TimeoutError) as e:
        print(f"  Network error: {e}")
        return None, {}


def log_credits(headers):
    remaining = headers.get("X-Requests-Remaining") or headers.get("x-requests-remaining")
    used      = headers.get("X-Requests-Used")      or headers.get("x-requests-used")
    if remaining is not None:
        print(f"  API credits — used: {used}  remaining: {remaining}")


# ---------------------------------------------------------------------------
# Matching logic
# ---------------------------------------------------------------------------

def build_octant_lookup(fights):
    """
    Build a lookup from a frozenset of two normalised fighter names → fight row.

    frozenset is used so {allen, costa} matches regardless of which fighter
    the API puts first.
    """
    lookup = {}
    for fight in fights:
        for key in fighter_pair_keys(fight.get("fighter_a", ""), fight.get("fighter_b", "")):
            if key not in lookup:
                lookup[key] = fight
    return lookup


def match_api_events(api_events, octant_lookup):
    """
    For every API event (single fight), check if its fighters match any
    UFC fight in our OCTANT data.

    Returns a dict:  fight_id → {
        api_event_id,
        commence_time (raw ISO),
        bookmakers: { book_key → {fighter_a_odds, fighter_b_odds} }
    }

    Where fighter_a / fighter_b are in OCTANT's ordering, not the API's.
    """
    matched = {}  # fight_id → match data

    for event in api_events:
        api_home = event.get("home_team", "")
        api_away = event.get("away_team", "")

        api_keys = fighter_pair_keys(api_home, api_away)
        octant_fight = next((octant_lookup.get(key) for key in api_keys if octant_lookup.get(key)), None)

        if not octant_fight:
            # This is a non-UFC fight — skip it
            continue

        fight_id = str(octant_fight.get("fight_id", ""))

        if fight_id not in matched:
            matched[fight_id] = {
                "api_event_id":  event.get("id", ""),
                "commence_time": event.get("commence_time", ""),
                "bookmakers":    {},
            }

        # Parse each bookmaker's h2h odds for this fight
        for bookmaker in event.get("bookmakers", []):
            book_key = bookmaker.get("key", "").lower()
            if book_key not in SPORTSBOOKS:
                continue

            markets = bookmaker.get("markets", [])
            h2h = next((m for m in markets if m.get("key") == "h2h"), None)
            if not h2h:
                continue

            outcomes = h2h.get("outcomes", [])
            if len(outcomes) < 2:
                continue

            # Build a name → outcome dict from the API outcomes
            api_odds_map = {
                normalise(o.get("name", "")): {
                    "name": o.get("name", ""),
                    "price": o.get("price", ""),
                }
                for o in outcomes
            }

            # Align to OCTANT's fighter_a / fighter_b ordering
            norm_a = normalise(octant_fight.get("fighter_a", ""))
            norm_b = normalise(octant_fight.get("fighter_b", ""))
            outcome_a = find_outcome_for_fighter(norm_a, api_odds_map)
            outcome_b = find_outcome_for_fighter(norm_b, api_odds_map)

            matched[fight_id]["bookmakers"][book_key] = {
                "api_bookmaker_key": bookmaker.get("key", ""),
                "api_bookmaker_title": bookmaker.get("title", SPORTSBOOKS[book_key]),
                "api_market_key": h2h.get("key", MARKET),
                "fighter_a_odds": outcome_a.get("price", "TBD"),
                "fighter_b_odds": outcome_b.get("price", "TBD"),
                "fighter_a_outcome_name": outcome_a.get("name", octant_fight.get("fighter_a", "")),
                "fighter_b_outcome_name": outcome_b.get("name", octant_fight.get("fighter_b", "")),
            }

    return matched


# ---------------------------------------------------------------------------
# Sheet name generation
# ---------------------------------------------------------------------------

def make_event_slug(event_id):
    """
    Derive a short, safe slug from an OCTANT event_id for use in sheet names.

    ufc_fight_night_allen_vs_costa_2026_05_16  → fn_allen_costa
    ufc_fight_night_song_vs_figueiredo_2026_05_30 → fn_song_figueiredo
    ufc_329_tbd_vs_tbd_2026_07_11              → 329
    ufc_freedom_250_2026_06_14                 → freedom_250
    """
    slug = str(event_id or "")
    slug = re.sub(r"_\d{4}_\d{2}_\d{2}$", "", slug)   # strip date
    slug = re.sub(r"^ufc_", "", slug)                   # strip leading "ufc_"
    slug = slug.replace("fight_night_", "fn_")          # shorten fight night
    slug = slug.replace("_vs_", "_")                    # remove "vs" connectors
    slug = re.sub(r"_tbd.*$", "", slug)                 # strip _tbd_tbd etc.
    slug = slug.strip("_")
    return slug[:26]   # leave room for the book prefix


def make_sheet_name(book_key, event_slug):
    """
    Build the final Excel sheet name.
    Excel caps sheet names at 31 characters — this always stays under that.
    """
    name = f"{BOOK_PREFIX[book_key]}{event_slug}"
    return name[:31]


# ---------------------------------------------------------------------------
# Row builders
# ---------------------------------------------------------------------------

def format_commence_time(raw_iso):
    """Convert ISO UTC string to a readable timestamp."""
    if not raw_iso:
        return ""
    try:
        dt = datetime.strptime(raw_iso, "%Y-%m-%dT%H:%M:%SZ")
        return dt.strftime("%Y-%m-%d %H:%M:%S UTC")
    except ValueError:
        return raw_iso


def build_rows_for_event_book(event_fights, event_row, book_key, matched_odds, book_was_returned, last_updated):
    """
    Build one output row per fight for a specific event + sportsbook sheet.

    event_fights    — list of OCTANT fight rows for this event
    event_row       — OCTANT event row (for event_id, event_name, timing)
    book_key        — "draftkings" | "fanduel" | "bet365"
    matched_odds    — the full matched dict from match_api_events()
    book_was_returned — whether this book appeared anywhere in the API response
    """
    rows = []
    event_id   = str(event_row.get("event_id", ""))
    event_name = get_event_name(event_row)
    # Fallback commence time from OCTANT if the API doesn't have it
    octant_time = format_commence_time(str(event_row.get("card_start_datetime", "") or ""))

    for fight in event_fights:
        fight_id  = str(fight.get("fight_id", ""))
        fighter_a = str(fight.get("fighter_a", ""))
        fighter_b = str(fight.get("fighter_b", ""))
        fight_name = f"{fighter_a} vs {fighter_b}"

        match = matched_odds.get(fight_id)

        if not book_was_returned:
            # The sportsbook wasn't in the API response at all
            fighter_a_odds = "TBD"
            fighter_b_odds = "TBD"
            api_event_id   = ""
            commence_time  = octant_time
            match_status   = "book_missing"

        elif match is None:
            # Book was returned but this specific fight has no line yet
            fighter_a_odds = "TBD"
            fighter_b_odds = "TBD"
            api_event_id   = ""
            commence_time  = octant_time
            match_status   = "no_odds"

        else:
            book_odds = match["bookmakers"].get(book_key)
            if book_odds:
                fighter_a_odds = book_odds.get("fighter_a_odds", "TBD")
                fighter_b_odds = book_odds.get("fighter_b_odds", "TBD")
                match_status   = "matched"
            else:
                # Fight was found in API for other books, but not this one
                fighter_a_odds = "TBD"
                fighter_b_odds = "TBD"
                match_status   = "no_odds"

            api_event_id  = match.get("api_event_id", "")
            commence_time = format_commence_time(match.get("commence_time", "")) or octant_time

        rows.append({
            "event_id":       event_id,
            "event_name":     event_name,
            "fight_id":       fight_id,
            "fight_name":     fight_name,
            "commence_time":  commence_time,
            "sportsbook":     SPORTSBOOKS[book_key],
            "fighter_a":      fighter_a,
            "fighter_a_odds": fighter_a_odds,
            "fighter_b":      fighter_b,
            "fighter_b_odds": fighter_b_odds,
            "market_type":    MARKET,
            "api_event_id":   api_event_id,
            "match_status":   match_status,
            "last_updated":   last_updated,
        })

    return rows


# ---------------------------------------------------------------------------
# Workbook helpers
# ---------------------------------------------------------------------------

def style_header(sheet):
    hfill = PatternFill(start_color=COLOR_HEADER_BG, end_color=COLOR_HEADER_BG, fill_type="solid")
    hfont = Font(color=COLOR_HEADER_TEXT, bold=True)
    for cell in sheet[1]:
        cell.fill = hfill
        cell.font = hfont
        cell.alignment = Alignment(horizontal="center")


def set_column_widths(sheet):
    widths = {
        "event_id":       46,
        "event_name":     36,
        "fight_id":       56,
        "fight_name":     34,
        "commence_time":  24,
        "sportsbook":     14,
        "fighter_a":      22,
        "fighter_a_odds": 14,
        "fighter_b":      22,
        "fighter_b_odds": 14,
        "market_type":    12,
        "api_event_id":   34,
        "match_status":   14,
        "last_updated":   20,
    }
    for col_cells in sheet.columns:
        header = str(col_cells[0].value or "").lower()
        letter = col_cells[0].column_letter
        sheet.column_dimensions[letter].width = widths.get(header, 16)


def apply_status_row_colors(sheet):
    """
    Color each data row by its match_status value.

    matched      → light green  (has real odds)
    no_odds      → light amber  (fight exists, no line yet)
    book_missing → light slate  (sportsbook not in API response)
    """
    status_col = None
    for cell in sheet[1]:
        if str(cell.value or "").lower() == "match_status":
            status_col = cell.column
            break

    if not status_col:
        return

    for i, row in enumerate(sheet.iter_rows(min_row=2)):
        status = str(row[status_col - 1].value or "").lower()
        hex_color = STATUS_FILLS.get(status, ALT_FILL)
        row_fill = PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")
        for cell in row:
            cell.fill = row_fill


def write_sheet(workbook, sheet_name, rows, book_key):
    """Create or replace a sheet, write rows, apply formatting."""
    if sheet_name in workbook.sheetnames:
        del workbook[sheet_name]

    sheet = workbook.create_sheet(title=sheet_name)
    sheet.append(COLUMNS)

    for row in rows:
        sheet.append([row.get(col, "") for col in COLUMNS])

    apply_status_row_colors(sheet)
    set_column_widths(sheet)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    style_header(sheet)   # always last so header overrides row fills

    return len(rows)


def load_or_create_history_workbook():
    """Load sportsbook_odds_hub_chart.xlsx, or create it if missing."""
    if ODDS_CHART_HUB.exists() and ODDS_CHART_HUB.stat().st_size > 0:
        try:
            return load_workbook(ODDS_CHART_HUB)
        except Exception:
            pass

    workbook = Workbook()
    if "Sheet" in workbook.sheetnames:
        del workbook["Sheet"]
    return workbook


def ensure_history_sheet(workbook):
    """Create odds_history with headers if it does not already exist."""
    if HISTORY_SHEET not in workbook.sheetnames:
        sheet = workbook.create_sheet(title=HISTORY_SHEET)
        sheet.append(HISTORY_COLUMNS)
        style_header(sheet)
        set_history_column_widths(sheet)
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        return sheet

    sheet = workbook[HISTORY_SHEET]
    if sheet.max_row == 0 or all(cell.value is None for cell in sheet[1]):
        sheet.append(HISTORY_COLUMNS)

    return sheet


def set_history_column_widths(sheet):
    widths = {
        "snapshot_id": 72,
        "snapshot_time_utc": 24,
        "snapshot_time_local": 24,
        "event_id": 46,
        "event_name": 36,
        "event_date": 14,
        "fight_id": 56,
        "fight_name": 34,
        "sportsbook": 14,
        "market_type": 12,
        "fighter_name": 22,
        "opponent_name": 22,
        "odds": 10,
        "odds_format": 14,
        "api_event_id": 34,
        "api_bookmaker_key": 18,
        "api_bookmaker_title": 20,
        "api_market_key": 16,
        "api_outcome_name": 22,
        "source": 18,
        "last_updated": 20,
    }
    for col_cells in sheet.columns:
        header = str(col_cells[0].value or "").lower()
        letter = col_cells[0].column_letter
        sheet.column_dimensions[letter].width = widths.get(header, 16)


def existing_history_keys(sheet):
    """
    Return duplicate guard keys already present in odds_history.

    A duplicate for the same run is:
      same snapshot_time_utc + fight_id + sportsbook + fighter_name + market_type
    """
    rows = list(sheet.iter_rows(values_only=True))
    if not rows:
        return set()

    headers = [str(h or "") for h in rows[0]]
    index = {name: i for i, name in enumerate(headers)}
    required = ["snapshot_time_utc", "fight_id", "sportsbook", "fighter_name", "market_type"]

    if any(name not in index for name in required):
        return set()

    keys = set()
    for row in rows[1:]:
        keys.add(tuple(str(row[index[name]] or "") for name in required))

    return keys


def build_history_rows(matched_odds, fights, events_by_id, snapshot_time_utc, snapshot_time_local, last_updated):
    """
    Build timestamped chart/history rows from the same matched API response
    used for sportsbook_odds_hub.xlsx.

    This intentionally records real odds only. Placeholder TBD rows are kept
    in the latest workbook, but they are not useful for line movement charts.
    """
    fights_by_id = {str(fight.get("fight_id", "")): fight for fight in fights}
    history_rows = []

    for fight_id, match in matched_odds.items():
        fight = fights_by_id.get(fight_id)
        if not fight:
            continue

        event_id = str(fight.get("event_id", ""))
        event_row = events_by_id.get(event_id, {})
        event_name = get_event_name(event_row)
        event_date = str(event_row.get("event_date", "") or "")
        fighter_a = str(fight.get("fighter_a", ""))
        fighter_b = str(fight.get("fighter_b", ""))
        fight_name = f"{fighter_a} vs {fighter_b}"

        for book_key, book_odds in match.get("bookmakers", {}).items():
            sportsbook = SPORTSBOOKS.get(book_key, book_odds.get("api_bookmaker_title", book_key))
            outcomes = [
                {
                    "fighter_name": fighter_a,
                    "opponent_name": fighter_b,
                    "odds": book_odds.get("fighter_a_odds", ""),
                    "api_outcome_name": book_odds.get("fighter_a_outcome_name", fighter_a),
                },
                {
                    "fighter_name": fighter_b,
                    "opponent_name": fighter_a,
                    "odds": book_odds.get("fighter_b_odds", ""),
                    "api_outcome_name": book_odds.get("fighter_b_outcome_name", fighter_b),
                },
            ]

            for outcome in outcomes:
                if not is_real_odds(outcome["odds"]):
                    continue

                snapshot_id = make_snapshot_id(
                    snapshot_time_utc,
                    fight_id,
                    sportsbook,
                    MARKET,
                    outcome["fighter_name"],
                )

                history_rows.append({
                    "snapshot_id": snapshot_id,
                    "snapshot_time_utc": snapshot_time_utc,
                    "snapshot_time_local": snapshot_time_local,
                    "event_id": event_id,
                    "event_name": event_name,
                    "event_date": event_date,
                    "fight_id": fight_id,
                    "fight_name": fight_name,
                    "sportsbook": sportsbook,
                    "market_type": MARKET,
                    "fighter_name": outcome["fighter_name"],
                    "opponent_name": outcome["opponent_name"],
                    "odds": outcome["odds"],
                    "odds_format": ODDS_FORMAT,
                    "api_event_id": match.get("api_event_id", ""),
                    "api_bookmaker_key": book_odds.get("api_bookmaker_key", book_key),
                    "api_bookmaker_title": book_odds.get("api_bookmaker_title", sportsbook),
                    "api_market_key": book_odds.get("api_market_key", MARKET),
                    "api_outcome_name": outcome["api_outcome_name"],
                    "source": "The Odds API",
                    "last_updated": last_updated,
                })

    return history_rows


def append_odds_history(matched_odds, fights, events_by_id, last_updated):
    """Append one timestamped odds snapshot into sportsbook_odds_hub_chart.xlsx."""
    snapshot_time_utc, snapshot_time_local = get_snapshot_times()
    history_rows = build_history_rows(
        matched_odds,
        fights,
        events_by_id,
        snapshot_time_utc,
        snapshot_time_local,
        last_updated,
    )

    workbook = load_or_create_history_workbook()
    sheet = ensure_history_sheet(workbook)
    duplicate_keys = existing_history_keys(sheet)
    appended = 0
    seen_this_run = set()

    for row in history_rows:
        duplicate_key = (
            row["snapshot_time_utc"],
            row["fight_id"],
            row["sportsbook"],
            row["fighter_name"],
            row["market_type"],
        )

        if duplicate_key in duplicate_keys or duplicate_key in seen_this_run:
            continue

        sheet.append([row.get(col, "") for col in HISTORY_COLUMNS])
        seen_this_run.add(duplicate_key)
        appended += 1

    style_header(sheet)
    set_history_column_widths(sheet)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    atomic_workbook_save(workbook, ODDS_CHART_HUB)

    print(f"\nWriting {ODDS_CHART_HUB.name} ...")
    print(f"  Odds history workbook updated: {ODDS_CHART_HUB}")
    print(f"  History rows appended: {appended}")
    print(f"  Snapshot timestamp UTC: {snapshot_time_utc}")
    print(f"  Snapshot timestamp local: {snapshot_time_local}")

    return appended, snapshot_time_utc


def load_or_create_workbook():
    if ODDS_HUB.exists() and ODDS_HUB.stat().st_size > 0:
        try:
            return load_workbook(ODDS_HUB)
        except Exception:
            pass
    wb = Workbook()
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]
    return wb


# ---------------------------------------------------------------------------
# Write best odds back to octant_data_hub.xlsx
# ---------------------------------------------------------------------------

def write_best_odds_to_hub(matched_odds, fights, last_updated):
    """
    Write a dk_moneyline sheet to octant_data_hub.xlsx so the frontend can
    read DraftKings odds without touching sportsbook_odds_hub.xlsx.

    Only rows with real numeric DK odds are written — TBD fights are omitted
    so the frontend falls back to moneyline_odds (UFC source) for those.

    Saving the hub file also updates its mtime, which triggers the frontend
    heartbeat to refresh within 5 seconds.
    """
    if not OCTANT_HUB.exists() or OCTANT_HUB.stat().st_size == 0:
        print("  Skipping hub update — octant_data_hub.xlsx not found.")
        return

    fights_by_id = {str(f.get("fight_id", "")): f for f in fights}
    rows = []

    for fight_id, match in matched_odds.items():
        dk_odds = match["bookmakers"].get("draftkings")
        if not dk_odds:
            continue
        a_odds = dk_odds.get("fighter_a_odds", "TBD")
        b_odds = dk_odds.get("fighter_b_odds", "TBD")
        if a_odds == "TBD" or b_odds == "TBD":
            continue

        fight = fights_by_id.get(fight_id, {})
        fighter_a = str(fight.get("fighter_a", ""))
        fighter_b = str(fight.get("fighter_b", ""))

        try:
            favorite = fighter_a if float(a_odds) < float(b_odds) else fighter_b
            underdog = fighter_b if float(a_odds) < float(b_odds) else fighter_a
        except (ValueError, TypeError):
            favorite = ""
            underdog = ""

        rows.append({
            "fight_id":       fight_id,
            "fighter_a_odds": a_odds,
            "fighter_b_odds": b_odds,
            "favorite":       favorite,
            "underdog":       underdog,
            "last_updated":   last_updated,
        })

    try:
        wb = load_workbook(OCTANT_HUB)
    except Exception as e:
        print(f"  Could not load {OCTANT_HUB.name} for hub update: {e}")
        return

    sheet_name = "dk_moneyline"
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(title=sheet_name)

    cols = ["fight_id", "fighter_a_odds", "fighter_b_odds", "favorite", "underdog", "last_updated"]
    ws.append(cols)
    for row in rows:
        ws.append([row.get(c, "") for c in cols])

    atomic_workbook_save(wb, OCTANT_HUB)
    print(f"  Updated dk_moneyline in {OCTANT_HUB.name} — {len(rows)} fights with DK odds")


# ---------------------------------------------------------------------------
# Old generic sheets cleanup
# ---------------------------------------------------------------------------

def remove_old_generic_sheets(workbook):
    """
    Remove the flat sheets from the previous version of this script
    (draftkings_moneyline, fanduel_moneyline, bet365_moneyline) so the
    workbook doesn't accumulate stale tabs after upgrading.
    """
    old_names = ["draftkings_moneyline", "fanduel_moneyline", "bet365_moneyline"]
    for name in old_names:
        if name in workbook.sheetnames:
            del workbook[name]
            print(f"  Removed old sheet '{name}'")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    ensure_env_file()

    api_key = load_api_key()
    if not api_key:
        return 1

    # ------------------------------------------------------------------
    # Step 1 — Load UFC source data
    # ------------------------------------------------------------------
    print(f"Loading UFC data from {OCTANT_HUB.name} ...")
    events_by_id, fights = load_octant_data()

    if not events_by_id or not fights:
        print("No events or fights found. Run scraper.py first.")
        return 1

    # Group fights by event_id
    fights_by_event = {}
    for fight in fights:
        eid = str(fight.get("event_id", ""))
        fights_by_event.setdefault(eid, []).append(fight)

    print(f"  UFC events loaded : {len(events_by_id)}")
    print(f"  UFC fights loaded : {len(fights)}")

    # ------------------------------------------------------------------
    # Step 2 — Fetch API odds
    # ------------------------------------------------------------------
    print(f"\nFetching MMA odds from The Odds API ...")
    api_data, resp_headers = fetch_odds(api_key)

    if api_data is None:
        print("No data returned. Check the error above.")
        return 1

    print(f"  MMA events returned by API: {len(api_data)}")
    log_credits(resp_headers)

    # ------------------------------------------------------------------
    # Step 3 — Match API fights to OCTANT fights
    # ------------------------------------------------------------------
    print(f"\nMatching API events to UFC fights ...")
    octant_lookup = build_octant_lookup(fights)
    matched_odds  = match_api_events(api_data, octant_lookup)

    total_matched   = len(matched_odds)
    total_no_odds   = len(fights) - total_matched
    print(f"  UFC fights matched to API: {total_matched}")
    print(f"  UFC fights with no odds yet: {total_no_odds}")

    # Determine which books actually appeared in any API response
    books_returned = set()
    for event in api_data:
        for bm in event.get("bookmakers", []):
            bk = bm.get("key", "").lower()
            if bk in SPORTSBOOKS:
                books_returned.add(bk)

    print()
    for bk, display in SPORTSBOOKS.items():
        if bk in books_returned:
            print(f"  {display}: returned by API")
        else:
            print(f"  {display}: NOT returned by API — all odds will show TBD")

    # ------------------------------------------------------------------
    # Step 4 — Write workbook
    # ------------------------------------------------------------------
    last_updated = get_timestamp()
    print(f"\nWriting {ODDS_HUB.name} ...")
    workbook = load_or_create_workbook()
    remove_old_generic_sheets(workbook)

    sheets_created = []

    for event_id, event_row in events_by_id.items():
        event_fights = fights_by_event.get(event_id, [])
        if not event_fights:
            continue

        event_slug = make_event_slug(event_id)
        event_name = get_event_name(event_row)

        for book_key in SPORTSBOOKS:
            book_was_returned = book_key in books_returned
            sheet_name = make_sheet_name(book_key, event_slug)

            rows = build_rows_for_event_book(
                event_fights,
                event_row,
                book_key,
                matched_odds,
                book_was_returned,
                last_updated,
            )

            count = write_sheet(workbook, sheet_name, rows, book_key)
            sheets_created.append(sheet_name)

            matched_count  = sum(1 for r in rows if r["match_status"] == "matched")
            no_odds_count  = sum(1 for r in rows if r["match_status"] == "no_odds")
            missing_count  = sum(1 for r in rows if r["match_status"] == "book_missing")

            status_str = f"matched={matched_count} no_odds={no_odds_count} book_missing={missing_count}"

            if not book_was_returned and book_key == "bet365":
                print(f"  [{sheet_name}] Bet365 not returned for this UFC event. ({count} rows, all TBD)")
            else:
                print(f"  [{sheet_name}] {count} fight(s) — {status_str}")

    atomic_workbook_save(workbook, ODDS_HUB)

    print(f"\nLatest odds workbook updated: {ODDS_HUB}")
    print(f"Done. {len(sheets_created)} sheet(s) written to {ODDS_HUB.name}")
    print(f"Sheets: {', '.join(sheets_created)}")

    # ------------------------------------------------------------------
    # Step 5 — Append chart/history snapshots
    # ------------------------------------------------------------------
    append_odds_history(matched_odds, fights, events_by_id, last_updated)

    # ------------------------------------------------------------------
    # Step 6 — Sync best odds into octant_data_hub.xlsx for the frontend
    # ------------------------------------------------------------------
    print(f"\nSyncing DK odds into {OCTANT_HUB.name} ...")
    write_best_odds_to_hub(matched_odds, fights, last_updated)

    return 0


if __name__ == "__main__":
    sys.exit(main())
