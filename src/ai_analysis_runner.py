"""
OCTANT AI Analysis Runner

Reads fight/card data from octant_data_hub.xlsx, finds the active or
next upcoming event, and sends each fight individually to a local n8n
webhook. Results are collected into a single JSON file and a Markdown
review after all fights are processed.

Flow:
  octant_data_hub.xlsx  →  this script  →  n8n webhook (one fight at a time)
                                        →  output/fight_ai_scores.json
                                        →  output/style_clash_output_review.md
"""

import json
import os
from zoneinfo import ZoneInfo
import sys
import time
from datetime import date, datetime
from pathlib import Path

import openpyxl
import requests

# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------

PROJECT_ROOT        = Path(__file__).resolve().parent.parent
OCTANT_HUB          = PROJECT_ROOT / "output" / "octant_data_hub.xlsx"
WEBHOOK_URL         = os.environ.get("N8N_STYLE_CLASH_WEBHOOK_URL", "http://localhost:5678/webhook/fight-analysis")
N8N_TIMEOUT_SECONDS = 90
AI_REQUEST_DELAY_SECONDS = 2

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def read_sheet(workbook, sheet_name):
    """
    Read a sheet into a list of dicts, using the first row as column headers.
    Returns None if the sheet is missing, [] if it exists but is empty.
    """
    if sheet_name not in workbook.sheetnames:
        return None

    ws = workbook[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    headers = [str(h or "").strip().lower() for h in rows[0]]
    result = []
    for row in rows[1:]:
        row_dict = dict(zip(headers, row))
        if any(v for v in row_dict.values()):
            result.append(row_dict)

    return result


def cell_str(value):
    """Convert a cell value to a clean string, or empty string if None/blank."""
    if value is None:
        return ""
    return str(value).strip()


def format_odds(value):
    """
    Format an odds value for the payload.
    Numbers come out of Excel as int/float — convert to '+150' / '-200' style.
    Returns 'TBD' if missing or blank.
    """
    if value is None or value == "":
        return "TBD"

    text = str(value).strip()
    if text in ("", "TBD", "tbd"):
        return "TBD"

    try:
        n = int(float(text))
        return f"+{n}" if n > 0 else str(n)
    except (ValueError, TypeError):
        return text


def normalize_response(response_data):
    """
    Normalize an n8n response into a list of fight result objects.
    Handles: single object, list of objects, or {"fights": [...]} wrapper.
    """
    if isinstance(response_data, list):
        return response_data
    if isinstance(response_data, dict):
        if "fights" in response_data and isinstance(response_data["fights"], list):
            return response_data["fights"]
        return [response_data]
    return [response_data]


def md_val(obj, key, fallback="—"):
    """Get a string value from a dict, return fallback if missing or blank."""
    v = obj.get(key)
    if v is None or str(v).strip() == "":
        return fallback
    return str(v).strip()


def score_fmt(val):
    """Format a numeric score as 'X / 10', or return as-is if not a number."""
    try:
        float(val)
        return f"{val} / 10"
    except (ValueError, TypeError):
        return val


# ---------------------------------------------------------------------------
# Step 1 — Load workbook
# ---------------------------------------------------------------------------

print("=" * 60)
print("OCTANT AI Analysis Runner")
print("=" * 60)

if not OCTANT_HUB.exists():
    print(f"\n[ERROR] Workbook not found: {OCTANT_HUB}")
    print("        Run scraper.py first to generate it.")
    sys.exit(1)

print(f"\n[1] Loading workbook: {OCTANT_HUB.name}")
try:
    wb = openpyxl.load_workbook(OCTANT_HUB, data_only=True)
except Exception as e:
    print(f"[ERROR] Could not open workbook: {e}")
    sys.exit(1)

# ---------------------------------------------------------------------------
# Step 2 — Print sheet names
# ---------------------------------------------------------------------------

print(f"[2] Sheets found: {', '.join(wb.sheetnames)}")

# ---------------------------------------------------------------------------
# Step 3 — Read sheets
# ---------------------------------------------------------------------------

print("\n[3] Reading sheets ...")

events_rows = read_sheet(wb, "events")
if events_rows is None:
    print("[ERROR] 'events' sheet is missing from the workbook.")
    sys.exit(1)
print(f"      events         : {len(events_rows)} rows")

fights_rows = read_sheet(wb, "fights")
if fights_rows is None:
    print("[ERROR] 'fights' sheet is missing from the workbook.")
    sys.exit(1)
print(f"      fights         : {len(fights_rows)} rows")

# Odds — prefer dk_moneyline (DraftKings API), fall back to moneyline_odds (UFC website)
dk_odds_rows  = read_sheet(wb, "dk_moneyline")   or []
ufc_odds_rows = read_sheet(wb, "moneyline_odds") or []
status_rows   = read_sheet(wb, "event_status")   or []

dk_odds_by_fight  = {cell_str(r.get("fight_id")): r for r in dk_odds_rows  if r.get("fight_id")}
ufc_odds_by_fight = {cell_str(r.get("fight_id")): r for r in ufc_odds_rows if r.get("fight_id")}

print(f"      dk_moneyline   : {len(dk_odds_rows)} rows")
print(f"      moneyline_odds : {len(ufc_odds_rows)} rows")
print(f"      event_status   : {len(status_rows)} rows")

# ---------------------------------------------------------------------------
# Step 4 — Find the active/upcoming event
# ---------------------------------------------------------------------------

print("\n[4] Selecting active/upcoming event ...")

selected_event = None

# Priority 1: live event from event_status sheet
if status_rows:
    for row in status_rows:
        if cell_str(row.get("event_status")).lower() == "live":
            event_id = cell_str(row.get("event_id"))
            for ev in events_rows:
                if cell_str(ev.get("event_id")) == event_id:
                    selected_event = ev
                    print(f"      → Found LIVE event from event_status sheet.")
                    break
        if selected_event:
            break

# Priority 2: next upcoming event by date
if not selected_event:
    today = datetime.now(ZoneInfo("America/New_York")).date()
    upcoming = []
    for ev in events_rows:
        event_date_raw = ev.get("event_date")
        if not event_date_raw:
            continue
        try:
            if hasattr(event_date_raw, "date"):
                event_date = event_date_raw.date()
            else:
                parts = str(event_date_raw).strip()[:10].split("-")
                event_date = date(int(parts[0]), int(parts[1]), int(parts[2]))
            if event_date >= today:
                upcoming.append((event_date, ev))
        except (ValueError, IndexError):
            continue

    if upcoming:
        upcoming.sort(key=lambda x: x[0])
        selected_event = upcoming[0][1]
        print(f"      → No live event found. Using next upcoming event by date.")

if not selected_event:
    print("[ERROR] No active or upcoming events found in the events sheet.")
    sys.exit(1)

event_id   = cell_str(selected_event.get("event_id"))
event_name = cell_str(selected_event.get("event_name"))
event_date_raw = selected_event.get("event_date")

if hasattr(event_date_raw, "strftime"):
    event_date = str(event_date_raw)[:10]
else:
    event_date = str(event_date_raw or "")[:10]

print(f"\n      Event selected : {event_name}")
print(f"      Event ID       : {event_id}")
print(f"      Event Date     : {event_date}")

# ---------------------------------------------------------------------------
# Step 5 — Get all fights for this event
# ---------------------------------------------------------------------------

print("\n[5] Loading fights for selected event ...")

event_fights = [
    r for r in fights_rows
    if cell_str(r.get("event_id")) == event_id
]

if not event_fights:
    print(f"[ERROR] No fights found for event_id '{event_id}'.")
    sys.exit(1)

try:
    event_fights.sort(key=lambda r: int(r.get("fight_order") or 0))
except (ValueError, TypeError):
    pass

print(f"      {len(event_fights)} fights found.")

# ---------------------------------------------------------------------------
# Step 6 — Build per-fight payloads
# ---------------------------------------------------------------------------

print("\n[6] Building fight payloads ...")

fight_list = []
for fight in event_fights:
    fight_id  = cell_str(fight.get("fight_id"))
    fighter_a = cell_str(fight.get("fighter_a"))
    fighter_b = cell_str(fight.get("fighter_b"))

    dk  = dk_odds_by_fight.get(fight_id, {})
    ufc = ufc_odds_by_fight.get(fight_id, {})

    raw_a_odds = dk.get("fighter_a_odds") or ufc.get("fighter_a_odds")
    raw_b_odds = dk.get("fighter_b_odds") or ufc.get("fighter_b_odds")
    raw_fav    = dk.get("favorite")       or ufc.get("favorite")
    raw_dog    = dk.get("underdog")       or ufc.get("underdog")

    fight_list.append({
        "fight_id":       fight_id,
        "fight_name":     f"{fighter_a} vs {fighter_b}",
        "fighter_a":      fighter_a,
        "fighter_b":      fighter_b,
        "weight_class":   cell_str(fight.get("weight_class")),
        "card_section":   cell_str(fight.get("card_section")),
        "card_position":  cell_str(fight.get("card_position")),
        "fighter_a_odds": format_odds(raw_a_odds),
        "fighter_b_odds": format_odds(raw_b_odds),
        "favorite":       cell_str(raw_fav),
        "underdog":       cell_str(raw_dog),
    })

print(f"      {len(fight_list)} fight payload(s) ready.")

# ---------------------------------------------------------------------------
# Step 7 — Send one fight at a time to n8n
# ---------------------------------------------------------------------------

print(f"\n[7] Sending fights to n8n one at a time ...")
print(f"      Webhook : {WEBHOOK_URL}")
print(f"      Timeout : {N8N_TIMEOUT_SECONDS}s per request")
print(f"      Delay   : {AI_REQUEST_DELAY_SECONDS}s between requests")
print()

total      = len(fight_list)
all_results   = []
failed_results = []

for i, fight in enumerate(fight_list, start=1):
    fight_name = fight["fight_name"]
    print(f"[{i}/{total}] Sending fight to n8n: {fight_name}")

    single_payload = {
        "source":     "octant_local_excel",
        "event_id":   event_id,
        "event_name": event_name,
        "event_date": event_date,
        "fights":     [fight],
    }

    try:
        response = requests.post(
            WEBHOOK_URL,
            json=single_payload,
            timeout=N8N_TIMEOUT_SECONDS,
            headers={"Content-Type": "application/json"},
        )

        try:
            response_data = response.json()
        except Exception:
            raise ValueError(f"Response was not valid JSON: {response.text[:200]}")

        fight_results = normalize_response(response_data)

        if not fight_results:
            raise ValueError("Normalized response was empty.")

        all_results.extend(fight_results)
        print(f"      [OK] Received style score for {fight_name}")

    except requests.exceptions.ConnectionError:
        msg = "Could not connect to n8n. Make sure the n8n workflow is published/active and n8n is running on http://localhost:5678."
        print(f"      [FAIL] {fight_name} — {msg}")
        failed_results.append({"fight_name": fight_name, "error": msg})

    except requests.exceptions.Timeout:
        msg = (
            f"Request timed out after {N8N_TIMEOUT_SECONDS}s. "
            "The n8n workflow may still be running — check the execution log. "
            f"Increase N8N_TIMEOUT_SECONDS if needed."
        )
        print(f"      [FAIL] {fight_name} — {msg}")
        failed_results.append({"fight_name": fight_name, "error": msg})

    except requests.exceptions.RequestException as e:
        msg = f"Request error: {e}"
        print(f"      [FAIL] {fight_name} — {msg}")
        failed_results.append({"fight_name": fight_name, "error": msg})

    except ValueError as e:
        print(f"      [FAIL] {fight_name} — {e}")
        failed_results.append({"fight_name": fight_name, "error": str(e)})

    # Delay between requests (skip after the last fight)
    if i < total:
        print(f"      Waiting {AI_REQUEST_DELAY_SECONDS} seconds before next request ...")
        time.sleep(AI_REQUEST_DELAY_SECONDS)

print()
print(f"      Succeeded : {len(all_results)}")
print(f"      Failed    : {len(failed_results)}")

if failed_results:
    print("\n      Failed fights:")
    for f in failed_results:
        print(f"        - {f['fight_name']}: {f['error']}")

if not all_results:
    print("\n[ERROR] No fights were successfully scored. Nothing to save.")
    sys.exit(1)

# ---------------------------------------------------------------------------
# Step 8 — Save raw JSON
# ---------------------------------------------------------------------------

JSON_OUT = PROJECT_ROOT / "output" / "fight_ai_scores.json"

print(f"\n[8] Saving raw JSON ...")

try:
    JSON_OUT.write_text(json.dumps(all_results, indent=2), encoding="utf-8")
    print(f"      Saved raw AI JSON to output/fight_ai_scores.json")
except Exception as e:
    print(f"[ERROR] Could not save JSON: {e}")

# ---------------------------------------------------------------------------
# Step 9 — Build and save Markdown review
# ---------------------------------------------------------------------------

MD_OUT    = PROJECT_ROOT / "output" / "style_clash_output_review.md"
timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

print(f"\n[9] Building Markdown review ...")

first = all_results[0] if all_results else {}
resp_event_id   = first.get("event_id")   or event_id
resp_event_name = first.get("event_name") or event_name

lines = []
lines.append("# OCTANT Style Clash Output Review")
lines.append("")
lines.append(f"Generated: {timestamp}")
lines.append("")
lines.append("## Event")
lines.append("")
lines.append(f"- **Event Name:** {resp_event_name}")
lines.append(f"- **Event ID:** {resp_event_id}")
lines.append(f"- **Total Fights Scored:** {len(all_results)}")
lines.append("")
lines.append("---")
lines.append("")

for fight in all_results:
    fight_name   = md_val(fight, "fight_name",  "Unknown Fight")
    fight_id     = md_val(fight, "fight_id")
    fighter_a    = md_val(fight, "fighter_a")
    fighter_b    = md_val(fight, "fighter_b")
    clash_score  = md_val(fight, "style_clash_score")
    clash_label  = md_val(fight, "style_clash_label")
    contrast     = md_val(fight, "style_contrast_type")
    confidence   = md_val(fight, "confidence")
    reason       = md_val(fight, "style_reason")
    fa_primary   = md_val(fight, "fighter_a_primary_archetype")
    fa_secondary = md_val(fight, "fighter_a_secondary_archetype")
    fb_primary   = md_val(fight, "fighter_b_primary_archetype")
    fb_secondary = md_val(fight, "fighter_b_secondary_archetype")

    lines.append(f"## {fight_name}")
    lines.append("")
    lines.append("| Field | Output |")
    lines.append("|---|---|")
    lines.append(f"| Fight ID | {fight_id} |")
    lines.append(f"| Style Clash Score | {score_fmt(clash_score)} |")
    lines.append(f"| Style Clash Label | {clash_label} |")
    lines.append(f"| Style Contrast Type | {contrast} |")
    lines.append(f"| Confidence | {score_fmt(confidence)} |")
    lines.append("")
    lines.append("### Fighter Archetypes")
    lines.append("")
    lines.append("| Fighter | Primary Archetype | Secondary Archetype |")
    lines.append("|---|---|---|")
    lines.append(f"| {fighter_a} | {fa_primary} | {fa_secondary} |")
    lines.append(f"| {fighter_b} | {fb_primary} | {fb_secondary} |")
    lines.append("")
    lines.append("### Style Reason")
    lines.append("")
    lines.append(reason)
    lines.append("")
    lines.append("---")
    lines.append("")

try:
    MD_OUT.write_text("\n".join(lines), encoding="utf-8")
    print(f"      Saved readable Markdown review to output/style_clash_output_review.md")
except Exception as e:
    print(f"[ERROR] Could not save Markdown: {e}")

print("\n[OK] Done.")
