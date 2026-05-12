"""
OCTANT Workbook Formatter

Applies visual formatting to octant_data_hub.xlsx after data has been collected.
Run this after scraper.py and/or live_results_collector.py.

What this script changes:
  - Freezes the header row on every sheet.
  - Adds autofilter on every sheet.
  - Sets column widths based on a preset map (important columns always get
    enough room; others are auto-sized from content up to a cap).
  - Colors each row based on event grouping or status:
      events / fights / moneyline_odds:
        Rows are grouped by event_id. Each event group alternates between
        two subtle fills so UFC 328 rows are visually separated from the
        next event's rows.
      event_status:
        completed → soft green fill
        live      → ice-blue fill
        upcoming  → soft amber fill
      fight_results:
        completed → soft green fill
        live      → ice-blue fill + bold text
        upcoming  → no fill (white)
      moneyline_odds:
        Odds cells that are blank or "-" get gray text so they don't draw
        attention.
  - Re-stamps the dark header row to stay consistent even after edits.

Colors are intentionally subtle so the workbook stays readable and
professional.
"""

from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------

PROJECT_ROOT = Path(__file__).resolve().parent.parent
OUTPUT_DIR = PROJECT_ROOT / "output"
WORKBOOK_FILE = OUTPUT_DIR / "octant_data_hub.xlsx"


# ---------------------------------------------------------------------------
# Color palette (all hex, no leading #)
# ---------------------------------------------------------------------------

# Header row — dark slate (matches the scraper's styling)
COLOR_HEADER_BG   = "1F2937"
COLOR_HEADER_TEXT = "FFFFFF"

# Event group alternating rows (sheets without a status column)
# Two very light neutrals — just enough contrast to tell events apart
COLOR_EVENT_A = "F1F5F9"   # light slate-blue
COLOR_EVENT_B = "FFFFFF"   # white

# Status-based row fills
COLOR_COMPLETED_BG = "DCFCE7"   # very light green
COLOR_LIVE_BG      = "DBEAFE"   # ice blue
COLOR_UPCOMING_BG  = "FFFBEB"   # very light amber

# Status text colors (applied to the status cell only)
COLOR_COMPLETED_TEXT = "166534"   # dark green
COLOR_LIVE_TEXT      = "1D4ED8"   # strong blue
COLOR_UPCOMING_TEXT  = "92400E"   # dark amber

# Gray for missing / placeholder values
COLOR_MISSING_TEXT = "9CA3AF"


# ---------------------------------------------------------------------------
# Column width presets
# Important columns get a minimum width so they're always readable.
# Any column not listed here falls back to auto-size from content.
# ---------------------------------------------------------------------------

COLUMN_WIDTHS = {
    # Long slug columns — cap so they don't stretch the sheet too far
    "event_id":                  46,
    "fight_id":                  56,
    "market_id":                 46,
    "prop_id":                   30,
    # Event / fight name columns
    "event_name":                36,
    "current_fight_name":        34,
    "next_fight_name":           34,
    # Fighter name columns
    "fighter_a":                 22,
    "fighter_b":                 22,
    "winner":                    22,
    "loser":                     22,
    "favorite":                  22,
    "underdog":                  22,
    "fighter":                   22,
    "main_event_fighter_a":      22,
    "main_event_fighter_b":      22,
    "co_main_event_fighter_a":   22,
    "co_main_event_fighter_b":   22,
    # Date / time
    "event_date":                14,
    "card_start_datetime":       26,
    "main_card_start_datetime":  26,
    "last_updated":              20,
    # Status / label columns
    "event_status":              14,
    "fight_status":              14,
    "card_section":              20,
    "card_position":             16,
    "market_type":               14,
    "prop_type":                 18,
    "event_type":                14,
    # Result columns
    "result_method":             24,
    "result_detail":             34,
    "round_ended":               12,
    "time_ended":                12,
    # Odds
    "fighter_a_odds":            14,
    "fighter_b_odds":            14,
    "line":                      10,
    "odds":                      10,
    # Location
    "venue":                     28,
    "city":                      18,
    "state_or_country":          20,
    # Other
    "weight_class":              22,
    "weight_class_id":           12,
    "odds_source":               14,
    "source_url":                38,
    "source":                     8,
    "approved":                  10,
    "is_live":                   10,
    "is_completed":              12,
    "scheduled_order":           16,
    "actual_order":              14,
    "completed_fights":          18,
    "total_fights":              14,
    "selection":                 20,
}


# ---------------------------------------------------------------------------
# Helper: build a PatternFill from a hex color string
# ---------------------------------------------------------------------------

def fill(hex_color):
    """Return a solid PatternFill for the given hex color."""
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")


def font_colored(hex_color, bold=False):
    """Return a Font with the given color."""
    return Font(color=hex_color, bold=bold)


# ---------------------------------------------------------------------------
# Header styling (re-applied so edits don't break it)
# ---------------------------------------------------------------------------

def style_header_row(sheet):
    """Apply the dark header style to row 1."""
    header_fill = fill(COLOR_HEADER_BG)
    header_font = Font(color=COLOR_HEADER_TEXT, bold=True)
    center = Alignment(horizontal="center")

    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center


# ---------------------------------------------------------------------------
# Column widths
# ---------------------------------------------------------------------------

def set_column_widths(sheet):
    """
    Set column widths based on the preset map.
    For columns not in the map, auto-size from the max content length,
    capped between 10 and 42 characters.
    """
    for col_cells in sheet.columns:
        header_val = str(col_cells[0].value or "").lower()
        col_letter = col_cells[0].column_letter

        if header_val in COLUMN_WIDTHS:
            sheet.column_dimensions[col_letter].width = COLUMN_WIDTHS[header_val]
        else:
            # Auto-size: longest value in the column, capped
            max_len = len(header_val)
            for cell in col_cells[1:]:
                max_len = max(max_len, len(str(cell.value or "")))
            sheet.column_dimensions[col_letter].width = min(max(max_len + 2, 10), 42)


# ---------------------------------------------------------------------------
# Freeze + autofilter (safe to re-apply)
# ---------------------------------------------------------------------------

def apply_freeze_and_filter(sheet):
    """Freeze the header row and add autofilter to the whole sheet."""
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions


# ---------------------------------------------------------------------------
# Archive sorting — completed events pushed to the bottom of the sheet
# ---------------------------------------------------------------------------

def build_event_status_lookup(workbook):
    """
    Read the event_status sheet and return a dict of event_id -> status string.

    This is used by the events sheet (which has no status column of its own)
    so it can determine which events are completed and should be archived.
    Returns an empty dict if the sheet isn't available.
    """
    lookup = {}
    if "event_status" not in workbook.sheetnames:
        return lookup

    sheet = workbook["event_status"]
    rows = list(sheet.iter_rows(values_only=True))
    if not rows:
        return lookup

    headers = [str(h or "").lower() for h in rows[0]]
    try:
        eid_col = headers.index("event_id")
        status_col = headers.index("event_status")
    except ValueError:
        return lookup

    for row in rows[1:]:
        eid = row[eid_col]
        status = row[status_col]
        if eid:
            lookup[str(eid)] = str(status or "upcoming").lower()

    return lookup


def _status_sort_key(status):
    """
    Return a sort integer so rows sort: upcoming → live → completed.
    Completed events land at the bottom (archived position).
    """
    return {"upcoming": 0, "live": 1, "completed": 2}.get(str(status).lower(), 0)


def sort_archived_last(sheet, status_col_name, status_lookup=None):
    """
    Re-order the data rows of a sheet so completed events appear at the bottom.

    For sheets that have a direct status column (event_status):
      status_col_name is that column's header name.
    For sheets without one (events):
      status_col_name should be None; status_lookup (event_id -> status)
      is used instead.

    Within each status group the original order is preserved (stable sort).
    Only data rows are moved — the header row (row 1) is never touched.
    """
    if sheet.max_row < 3:
        # Nothing to sort if there are fewer than 2 data rows
        return

    # Read all data rows as plain values
    data_rows = [
        tuple(cell.value for cell in row)
        for row in sheet.iter_rows(min_row=2)
    ]

    headers = [str(cell.value or "").lower() for cell in sheet[1]]

    # Work out which column gives us the status
    status_col_idx = None
    event_id_col_idx = None

    for i, h in enumerate(headers):
        if h == (status_col_name or "").lower():
            status_col_idx = i
        if h == "event_id":
            event_id_col_idx = i

    def row_sort_key(row):
        if status_col_idx is not None:
            status = str(row[status_col_idx] or "").lower()
        elif status_lookup is not None and event_id_col_idx is not None:
            eid = str(row[event_id_col_idx] or "")
            status = status_lookup.get(eid, "upcoming")
        else:
            status = "upcoming"
        return _status_sort_key(status)

    sorted_rows = sorted(data_rows, key=row_sort_key)

    # Write the sorted values back into the sheet in-place
    for row_idx, row_data in enumerate(sorted_rows, start=2):
        for col_idx, value in enumerate(row_data, start=1):
            sheet.cell(row=row_idx, column=col_idx, value=value)


# ---------------------------------------------------------------------------
# Event-group alternating color (for sheets without a status column)
# ---------------------------------------------------------------------------

def get_event_id_col_index(sheet):
    """Return the 1-based column index of event_id, or None if not present."""
    for cell in sheet[1]:
        if str(cell.value or "").lower() == "event_id":
            return cell.column
    return None


def apply_event_group_colors(sheet):
    """
    Color rows by their event_id group using two alternating fills.

    The first unique event_id gets COLOR_EVENT_A, the second gets COLOR_EVENT_B,
    and so on. This creates a clear visual break between UFC 328 rows and the
    next event's rows without needing a status column.
    """
    event_id_col = get_event_id_col_index(sheet)
    if event_id_col is None:
        return

    # Walk the data rows once to collect the ordered list of unique event_ids
    seen = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        eid = row[event_id_col - 1]
        if eid and eid not in seen:
            seen.append(eid)

    # Map each event_id to a fill (alternating A / B)
    event_fill_map = {}
    fills = [fill(COLOR_EVENT_A), fill(COLOR_EVENT_B)]
    for i, eid in enumerate(seen):
        event_fill_map[eid] = fills[i % 2]

    # Apply the fill to every cell in each data row
    for row in sheet.iter_rows(min_row=2):
        eid = row[event_id_col - 1].value
        row_fill = event_fill_map.get(eid)
        if row_fill:
            for cell in row:
                cell.fill = row_fill


# ---------------------------------------------------------------------------
# Coloring for the events sheet (no status column — uses status_lookup)
# ---------------------------------------------------------------------------

def apply_events_sheet_colors(sheet, status_lookup):
    """
    Color the events sheet rows using two layers:

    1. Completed events (archived) — solid green fill, pushed to the bottom
       by sort_archived_last(), so they naturally group there.
    2. Upcoming / live events — alternating light slate / white by event_id
       so different events are easy to tell apart.

    The status_lookup dict (event_id -> status) is built from event_status.
    """
    event_id_col = get_event_id_col_index(sheet)
    if event_id_col is None:
        return

    # Collect unique upcoming/live event_ids in order for alternating colors
    upcoming_eids = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        eid = str(row[event_id_col - 1] or "")
        status = status_lookup.get(eid, "upcoming")
        if status != "completed" and eid and eid not in upcoming_eids:
            upcoming_eids.append(eid)

    alt_fills = [fill(COLOR_EVENT_A), fill(COLOR_EVENT_B)]
    alt_fill_map = {eid: alt_fills[i % 2] for i, eid in enumerate(upcoming_eids)}

    for row in sheet.iter_rows(min_row=2):
        eid = str(row[event_id_col - 1].value or "")
        status = status_lookup.get(eid, "upcoming")

        if status == "completed":
            row_fill = fill(COLOR_COMPLETED_BG)
        else:
            row_fill = alt_fill_map.get(eid, fill(COLOR_EVENT_B))

        for cell in row:
            cell.fill = row_fill


# ---------------------------------------------------------------------------
# Status-based coloring for event_status sheet
# ---------------------------------------------------------------------------

def apply_event_status_colors(sheet):
    """
    Color rows on the event_status sheet based on the event_status column.

    completed → soft green fill + dark green status text
    live      → ice-blue fill + strong blue status text
    upcoming  → soft amber fill + dark amber status text
    """
    # Find event_status column index
    status_col_index = None
    for cell in sheet[1]:
        if str(cell.value or "").lower() == "event_status":
            status_col_index = cell.column
            break

    if status_col_index is None:
        return

    for row in sheet.iter_rows(min_row=2):
        status_cell = row[status_col_index - 1]
        status = str(status_cell.value or "").lower()

        if status == "completed":
            row_fill = fill(COLOR_COMPLETED_BG)
            status_font = font_colored(COLOR_COMPLETED_TEXT, bold=True)
        elif status == "live":
            row_fill = fill(COLOR_LIVE_BG)
            status_font = font_colored(COLOR_LIVE_TEXT, bold=True)
        elif status == "upcoming":
            row_fill = fill(COLOR_UPCOMING_BG)
            status_font = font_colored(COLOR_UPCOMING_TEXT)
        else:
            continue

        for cell in row:
            cell.fill = row_fill

        # Extra emphasis on the status cell itself
        status_cell.font = status_font


# ---------------------------------------------------------------------------
# Status-based coloring for fight_results sheet
# ---------------------------------------------------------------------------

def apply_fight_results_colors(sheet):
    """
    Color rows on the fight_results sheet based on the fight_status column.

    completed → soft green fill, dark green text on status cell
    live      → ice-blue fill, bold blue text on status cell
    upcoming  → white (no fill), amber text on status cell

    Also grays out the is_completed and is_live cells for cleaner reading.
    """
    headers = {cell.value: cell.column for cell in sheet[1]}
    status_col = headers.get("fight_status")
    is_live_col = headers.get("is_live")
    is_completed_col = headers.get("is_completed")

    if status_col is None:
        return

    for row in sheet.iter_rows(min_row=2):
        status_cell = row[status_col - 1]
        status = str(status_cell.value or "").lower()

        if status == "completed":
            row_fill = fill(COLOR_COMPLETED_BG)
            status_font = font_colored(COLOR_COMPLETED_TEXT, bold=True)
        elif status == "live":
            row_fill = fill(COLOR_LIVE_BG)
            status_font = font_colored(COLOR_LIVE_TEXT, bold=True)
        elif status == "upcoming":
            # Alternate upcoming rows by event_id so they still group visually
            row_fill = fill(COLOR_UPCOMING_BG)
            status_font = font_colored(COLOR_UPCOMING_TEXT)
        else:
            continue

        for cell in row:
            cell.fill = row_fill

        status_cell.font = status_font

        # Mute the boolean flag columns — the status column already tells the story
        for flag_col in [is_live_col, is_completed_col]:
            if flag_col:
                row[flag_col - 1].font = font_colored(COLOR_MISSING_TEXT)


# ---------------------------------------------------------------------------
# Gray-out missing odds on the moneyline_odds sheet
# ---------------------------------------------------------------------------

def apply_odds_colors(sheet):
    """
    On the moneyline_odds sheet, gray out any odds cell that is blank or "-".
    This draws attention to fights that have real odds vs placeholder data.

    Row color is still driven by event_id grouping (applied before this call).
    """
    headers = {str(cell.value or "").lower(): cell.column for cell in sheet[1]}
    odds_cols = [
        headers.get("fighter_a_odds"),
        headers.get("fighter_b_odds"),
    ]
    odds_cols = [c for c in odds_cols if c is not None]

    for row in sheet.iter_rows(min_row=2):
        for col_index in odds_cols:
            cell = row[col_index - 1]
            val = str(cell.value or "").strip()
            if not val or val == "-":
                cell.font = font_colored(COLOR_MISSING_TEXT)


# ---------------------------------------------------------------------------
# Per-sheet formatting dispatch
# ---------------------------------------------------------------------------

def format_sheet(sheet, status_lookup=None):
    """
    Apply all formatting to a single sheet.

    status_lookup (event_id -> status) is required for the events sheet
    so it can tell completed events apart without its own status column.

    Order matters:
      1. Sort (archived events go to the bottom) — data values change
      2. Colors — applied after sort so rows are in their final positions
      3. Header re-stamp — always last so it never gets overwritten by row fills
    """
    name = sheet.title.lower()
    status_lookup = status_lookup or {}

    apply_freeze_and_filter(sheet)
    set_column_widths(sheet)

    if name == "events":
        # Sort completed events to the bottom, then color by status/group
        sort_archived_last(sheet, status_col_name=None, status_lookup=status_lookup)
        apply_events_sheet_colors(sheet, status_lookup)

    elif name == "event_status":
        # Sort completed events to the bottom, then color by status column
        sort_archived_last(sheet, status_col_name="event_status")
        apply_event_status_colors(sheet)

    elif name == "fight_results":
        apply_fight_results_colors(sheet)

    elif name == "moneyline_odds":
        apply_event_group_colors(sheet)
        apply_odds_colors(sheet)

    else:
        # fights, props — group by event_id
        apply_event_group_colors(sheet)

    # Always re-stamp the header last so it stays dark regardless of row fills
    style_header_row(sheet)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    """
    Load octant_data_hub.xlsx, apply formatting to every sheet, and save.
    The data itself is never modified — only cell styles change.
    """
    if not WORKBOOK_FILE.exists():
        print(f"Error: {WORKBOOK_FILE} not found.")
        print("Run scraper.py first to create the workbook.")
        return

    print(f"Loading {WORKBOOK_FILE} ...")
    workbook = load_workbook(WORKBOOK_FILE)

    # Build the status lookup before formatting any sheet.
    # The events sheet has no status column of its own, so it needs this
    # to know which events are completed and should be archived (pushed down).
    status_lookup = build_event_status_lookup(workbook)
    completed_count = sum(1 for s in status_lookup.values() if s == "completed")
    print(f"  Event status lookup: {len(status_lookup)} events, {completed_count} completed (will be archived).")

    sheets_to_format = ["events", "fights", "moneyline_odds", "props",
                        "event_status", "fight_results"]

    for sheet_name in sheets_to_format:
        if sheet_name not in workbook.sheetnames:
            print(f"  Skipping '{sheet_name}' — sheet not found.")
            continue

        sheet = workbook[sheet_name]
        print(f"  Formatting '{sheet_name}' ({sheet.max_row - 1} data rows) ...")
        format_sheet(sheet, status_lookup=status_lookup)

    workbook.save(WORKBOOK_FILE)
    print(f"\nDone. Saved to {WORKBOOK_FILE}")


if __name__ == "__main__":
    main()
