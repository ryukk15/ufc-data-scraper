"""
OCTANT V1 scraper.

This script collects UFC event and fight-card data from the official UFC site:
https://www.ufc.com/events

It exports one Excel workbook:
output/octant_data_hub.xlsx

The shared event_id column connects fights back to their event.
The shared fight_id column connects fights to odds and future props.
"""

import re
import sys
import unicodedata
from datetime import datetime, timedelta, timezone
from zoneinfo import ZoneInfo
from html import unescape
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.parse import urljoin
from urllib.request import Request, urlopen

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill


SOURCE_NAME = "UFC"
SOURCE_URL = "https://www.ufc.com/events"
MAX_EVENTS = 7
APPROVED_DEFAULT = "no"

EVENT_COLUMNS = [
    "event_id",
    "event_name",
    "event_type",
    "event_date",
    "card_start_datetime",
    "card_start_source",
    "main_card_start_datetime",
    "main_card_start_timestamp",
    "venue",
    "city",
    "state_or_country",
    "main_event_fighter_a",
    "main_event_fighter_b",
    "co_main_event_fighter_a",
    "co_main_event_fighter_b",
    "source",
    "source_url",
    "last_updated",
    "approved",
]

FIGHT_COLUMNS = [
    "event_id",
    "fight_id",
    "fight_order",
    "card_section",
    "card_position",
    "weight_class",
    "fighter_a",
    "fighter_b",
    "source_url",
    "last_updated",
    "approved",
]

MONEYLINE_ODDS_COLUMNS = [
    "event_id",
    "fight_id",
    "market_id",
    "market_type",
    "fighter_a",
    "fighter_b",
    "fighter_a_odds",
    "fighter_b_odds",
    "favorite",
    "underdog",
    "odds_source",
    "source_url",
    "last_updated",
    "approved",
]

PROPS_COLUMNS = [
    "event_id",
    "fight_id",
    "prop_id",
    "prop_type",
    "fighter",
    "selection",
    "line",
    "odds",
    "source",
    "source_url",
    "last_updated",
    "approved",
]

PROJECT_ROOT = Path(__file__).resolve().parent.parent
OUTPUT_DIR = PROJECT_ROOT / "output"
WORKBOOK_FILE = OUTPUT_DIR / "octant_data_hub.xlsx"


def get_current_timestamp():
    """Return a readable local timestamp for CSV rows."""
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def clean_text(value):
    """Remove HTML tags, extra spaces, and HTML entities from text."""
    if value is None:
        return ""

    value = re.sub(r"<[^>]+>", " ", str(value))
    value = unescape(value)
    return re.sub(r"\s+", " ", value).strip()


def slugify(value):
    """Turn names into simple lowercase IDs."""
    value = clean_text(value).lower()
    value = unicodedata.normalize("NFKD", value).encode("ascii", "ignore").decode("ascii")
    value = re.sub(r"[^a-z0-9]+", "_", value)
    return value.strip("_")


def fetch_page_html(url):
    """Download a UFC page and return its HTML."""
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


def get_event_type(event_name):
    """Label the event type in a simple way."""
    event_name = event_name.lower()

    if "fight night" in event_name:
        return "fight_night"

    if re.search(r"ufc\s+\d+", event_name):
        return "numbered"

    return "other"


def make_event_id(event_name, event_date):
    """Create a stable event ID from the event name and date."""
    base = slugify(event_name)
    date_part = clean_text(event_date).replace("-", "_")
    return f"{base}_{date_part}" if date_part else base


def make_fight_id(event_id, fighter_a, fighter_b):
    """Create a clean fight ID using event_id plus fighter names."""
    return f"{event_id}_{slugify(fighter_a)}_{slugify(fighter_b)}"


def get_favorite_and_underdog(fighter_a, fighter_b, fighter_a_odds, fighter_b_odds):
    """Use moneyline odds to identify the favorite and underdog."""
    try:
        odds_a = int(str(fighter_a_odds).replace("+", ""))
        odds_b = int(str(fighter_b_odds).replace("+", ""))
    except ValueError:
        return "", ""

    if odds_a < odds_b:
        return fighter_a, fighter_b

    if odds_b < odds_a:
        return fighter_b, fighter_a

    return "", ""


def timestamp_to_date(timestamp):
    """Convert UFC's timestamp into YYYY-MM-DD."""
    if not timestamp:
        return ""

    return datetime.fromtimestamp(int(timestamp), ZoneInfo("America/New_York")).strftime("%Y-%m-%d")


def timestamp_to_datetime_utc(timestamp):
    """Convert UFC's Unix timestamp into an ISO UTC datetime."""
    if not timestamp:
        return ""

    try:
        value = int(timestamp)
    except ValueError:
        return ""

    return datetime.fromtimestamp(value, timezone.utc).isoformat().replace("+00:00", "Z")


def estimate_card_start_datetime(main_card_timestamp, fight_rows):
    """
    Estimate the full card start from UFC's main-card timestamp.

    UFC exposes the main-card timestamp on the events listing. Until the source
    exposes exact prelim timing, this gives OCTANT a better anchor than a fixed
    6/8/10 PM assumption.
    """
    if not main_card_timestamp:
        return "", ""

    try:
        card_start = datetime.fromtimestamp(int(main_card_timestamp), timezone.utc)
    except ValueError:
        return "", ""

    card_sections = {clean_text(fight.get("card_section", "")).lower() for fight in fight_rows}

    if any("early prelim" in section for section in card_sections):
        card_start -= timedelta(hours=4)
        return card_start.isoformat().replace("+00:00", "Z"), "estimated_main_card_minus_4h"

    if any("prelim" in section for section in card_sections):
        card_start -= timedelta(hours=2)
        return card_start.isoformat().replace("+00:00", "Z"), "estimated_main_card_minus_2h"

    return card_start.isoformat().replace("+00:00", "Z"), "main_card_timestamp"


def parse_upcoming_event_cards(events_html):
    """
    Read UFC.com/events and return the next event links.

    The UFC page has upcoming events first, then past events. We only read the
    upcoming section and keep the first MAX_EVENTS unique event URLs.
    """
    upcoming_start = events_html.find('id="events-list-upcoming"')
    past_start = events_html.find('id="events-list-past"')
    if upcoming_start < 0:
        raise ValueError('UFC upcoming-events section was not found; existing data is preserved.')
    upcoming_html = events_html[upcoming_start:past_start if past_start > upcoming_start else None]

    event_cards = []
    seen_urls = set()

    headline_matches = list(
        re.finditer(
            r'<h3 class="c-card-event--result__headline"><a href="([^"]+)">([^<]+)</a>',
            upcoming_html,
            re.DOTALL,
        )
    )

    for index, link_match in enumerate(headline_matches):
        start = link_match.start()
        end = headline_matches[index + 1].start() if index + 1 < len(headline_matches) else len(upcoming_html)
        article = upcoming_html[start:end]

        event_url = urljoin(SOURCE_URL, link_match.group(1))
        if event_url in seen_urls:
            continue

        timestamp = ""
        timestamp_match = re.search(r'data-main-card-timestamp="([^"]*)"', article)
        if timestamp_match:
            timestamp = timestamp_match.group(1)

        venue = ""
        venue_match = re.search(r"<h5>\s*(.*?)\s*</h5>", article, re.DOTALL)
        if venue_match:
            venue = clean_text(venue_match.group(1))

        city = ""
        city_match = re.search(r'<span class="locality">(.*?)</span>', article, re.DOTALL)
        if city_match:
            city = clean_text(city_match.group(1))

        state = ""
        state_match = re.search(r'<span class="administrative-area">(.*?)</span>', article, re.DOTALL)
        if state_match:
            state = clean_text(state_match.group(1))

        country = ""
        country_match = re.search(r'<span class="country">(.*?)</span>', article, re.DOTALL)
        if country_match:
            country = clean_text(country_match.group(1))

        state_or_country = country
        if state and country:
            state_or_country = f"{state}, {country}"

        event_cards.append(
            {
                "event_url": event_url,
                "event_date": timestamp_to_date(timestamp),
                "main_card_start_datetime": timestamp_to_datetime_utc(timestamp),
                "main_card_start_timestamp": timestamp,
                "venue": venue,
                "city": city,
                "state_or_country": state_or_country,
            }
        )
        seen_urls.add(event_url)

        if len(event_cards) == MAX_EVENTS:
            break

    return event_cards


def get_event_name(event_html):
    """Get the full event name from the event detail page title."""
    title_match = re.search(r"<title>(.*?)\s*\|\s*UFC</title>", event_html, re.DOTALL)
    if title_match:
        return clean_text(title_match.group(1))

    heading_match = re.search(r"<h1>\s*(.*?)\s*</h1>", event_html, re.DOTALL)
    if heading_match:
        return clean_text(heading_match.group(1))

    return ""


def get_current_card_section(event_html, position):
    """Find which card section appears before this fight in the page."""
    section = ""

    for match in re.finditer(r'<h3 class="hidden">(.*?)</h3>', event_html, re.DOTALL):
        if match.start() > position:
            break
        section = clean_text(match.group(1))

    return section


def get_fighter_name(fight_html, corner_color):
    """Extract one fighter name from the red or blue corner."""
    block_match = re.search(
        rf'<div class="c-listing-fight__corner-name c-listing-fight__corner-name--{corner_color}">(.*?)</div>',
        fight_html,
        re.DOTALL,
    )
    if block_match:
        name_block = block_match.group(1)
        given_match = re.search(r'corner-given-name">(.*?)</span>', name_block, re.DOTALL)
        family_match = re.search(r'corner-family-name">(.*?)</span>', name_block, re.DOTALL)

        if given_match and family_match:
            return clean_text(f"{given_match.group(1)} {family_match.group(1)}")

        name = clean_text(name_block)
        if name:
            return name

    image_pattern = (
        rf'c-listing-fight__corner--{corner_color}.*?'
        rf'<img[^>]+alt="([^"]+)"[^>]+image-style-event-fight-card-upper-body'
    )
    image_match = re.search(image_pattern, fight_html, re.DOTALL)

    if image_match:
        return clean_text(image_match.group(1))

    return ""


def get_weight_class(fight_html):
    """Extract the fight weight class if UFC provides it."""
    match = re.search(r'<div class="c-listing-fight__class-text">(.*?)</div>', fight_html, re.DOTALL)
    if match:
        return clean_text(match.group(1))

    return ""


def get_moneyline_odds(fight_html):
    """Extract the two moneyline odds shown by UFC."""
    odds = re.findall(r'<span class="c-listing-fight__odds-amount">(.*?)</span>', fight_html, re.DOTALL)
    odds = [clean_text(value) for value in odds]

    if len(odds) >= 2:
        fighter_a_odds = "" if odds[0] == "-" else odds[0]
        fighter_b_odds = "" if odds[1] == "-" else odds[1]
        return fighter_a_odds, fighter_b_odds

    return "", ""


def make_fight_row(event_id, source_url, fight_html, fight_order, card_section, last_updated):
    """Build one row for fights.csv."""
    fighter_a = get_fighter_name(fight_html, "red")
    fighter_b = get_fighter_name(fight_html, "blue")
    fighter_a_odds, fighter_b_odds = get_moneyline_odds(fight_html)
    favorite, underdog = get_favorite_and_underdog(fighter_a, fighter_b, fighter_a_odds, fighter_b_odds)

    card_position = card_section
    if fight_order == 1:
        card_position = "Main Event"
    elif fight_order == 2:
        card_position = "Co-Main Event"

    return {
        "event_id": event_id,
        "fight_id": make_fight_id(event_id, fighter_a, fighter_b),
        "fight_order": fight_order,
        "card_section": card_section,
        "card_position": card_position,
        "weight_class": get_weight_class(fight_html),
        "fighter_a": fighter_a,
        "fighter_b": fighter_b,
        "fighter_a_odds": fighter_a_odds,
        "fighter_b_odds": fighter_b_odds,
        "favorite": favorite,
        "underdog": underdog,
        "odds_source": SOURCE_NAME,
        "source_url": source_url,
        "last_updated": last_updated,
        "approved": APPROVED_DEFAULT,
    }


def parse_fights_for_event(event_html, event_id, event_url, last_updated):
    """Parse all fights listed on one UFC event detail page."""
    fight_rows = []
    fight_starts = list(re.finditer(r'<div class="c-listing-fight"', event_html))

    for index, fight_start in enumerate(fight_starts):
        start = fight_start.start()
        end = fight_starts[index + 1].start() if index + 1 < len(fight_starts) else len(event_html)
        fight_html = event_html[start:end]
        card_section = get_current_card_section(event_html, start)
        fight_order = index + 1

        fight_row = make_fight_row(event_id, event_url, fight_html, fight_order, card_section, last_updated)

        if fight_row["fighter_a"] and fight_row["fighter_b"]:
            fight_rows.append(fight_row)

    return fight_rows


def make_event_row(event_card, event_name, event_id, fight_rows, last_updated):
    """Build one row for events.csv."""
    main_event = fight_rows[0] if fight_rows else {}
    co_main_event = fight_rows[1] if len(fight_rows) > 1 else {}
    card_start_datetime, card_start_source = estimate_card_start_datetime(
        event_card.get("main_card_start_timestamp", ""),
        fight_rows,
    )

    return {
        "event_id": event_id,
        "event_name": event_name,
        "event_type": get_event_type(event_name),
        "event_date": event_card["event_date"],
        "card_start_datetime": card_start_datetime,
        "card_start_source": card_start_source,
        "main_card_start_datetime": event_card["main_card_start_datetime"],
        "main_card_start_timestamp": event_card["main_card_start_timestamp"],
        "venue": event_card["venue"],
        "city": event_card["city"],
        "state_or_country": event_card["state_or_country"],
        "main_event_fighter_a": main_event.get("fighter_a", ""),
        "main_event_fighter_b": main_event.get("fighter_b", ""),
        "co_main_event_fighter_a": co_main_event.get("fighter_a", ""),
        "co_main_event_fighter_b": co_main_event.get("fighter_b", ""),
        "source": SOURCE_NAME,
        "source_url": event_card["event_url"],
        "last_updated": last_updated,
        "approved": APPROVED_DEFAULT,
    }


def scrape_ufc_events():
    """Scrape UFC events and fights from the official UFC site."""
    last_updated = get_current_timestamp()
    events_html = fetch_page_html(SOURCE_URL)
    event_cards = parse_upcoming_event_cards(events_html)

    if not event_cards:
        raise ValueError("No upcoming UFC events were found.")

    event_rows = []
    fight_rows = []

    for event_card in event_cards:
        event_html = fetch_page_html(event_card["event_url"])
        event_name = get_event_name(event_html)
        event_id = make_event_id(event_name, event_card["event_date"])
        event_fights = parse_fights_for_event(event_html, event_id, event_card["event_url"], last_updated)

        event_rows.append(make_event_row(event_card, event_name, event_id, event_fights, last_updated))
        fight_rows.extend(event_fights)

    return event_rows, fight_rows


def make_moneyline_odds_rows(fight_rows):
    """
    Build one moneyline odds row for each fight.

    This keeps odds in their own sheet so later we can add more odds markets
    without making the fights sheet messy.
    """
    moneyline_rows = []

    for fight in fight_rows:
        moneyline_rows.append(
            {
                "event_id": fight["event_id"],
                "fight_id": fight["fight_id"],
                "market_id": f'{fight["fight_id"]}_moneyline',
                "market_type": "moneyline",
                "fighter_a": fight["fighter_a"],
                "fighter_b": fight["fighter_b"],
                "fighter_a_odds": fight["fighter_a_odds"],
                "fighter_b_odds": fight["fighter_b_odds"],
                "favorite": fight["favorite"],
                "underdog": fight["underdog"],
                "odds_source": fight["odds_source"],
                "source_url": fight["source_url"],
                "last_updated": fight["last_updated"],
                "approved": fight["approved"],
            }
        )

    return moneyline_rows


def add_sheet(workbook, sheet_name, columns, rows):
    """Create one worksheet and fill it with headers and rows."""
    sheet = workbook.create_sheet(title=sheet_name)
    sheet.append(columns)

    for row in rows:
        sheet.append([row.get(column, "") for column in columns])

    style_sheet(sheet)


def style_sheet(sheet):
    """Add simple formatting so the workbook is easier to review."""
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


def save_workbook(event_rows, fight_rows, output_file):
    """Save all OCTANT data into one Excel workbook with multiple sheets."""
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    moneyline_odds_rows = make_moneyline_odds_rows(fight_rows)

    workbook = Workbook()
    default_sheet = workbook.active
    workbook.remove(default_sheet)

    add_sheet(workbook, "events", EVENT_COLUMNS, event_rows)
    add_sheet(workbook, "fights", FIGHT_COLUMNS, fight_rows)
    add_sheet(workbook, "moneyline_odds", MONEYLINE_ODDS_COLUMNS, moneyline_odds_rows)
    add_sheet(workbook, "props", PROPS_COLUMNS, [])

    temporary = output_file.with_suffix(".tmp.xlsx")
    workbook.save(temporary)
    temporary.replace(output_file)


def main():
    """
    Run the OCTANT V1 pipeline:
    1. Scrape UFC.com/events.
    2. Scrape each event page for fights.
    3. Save output/octant_data_hub.xlsx.
    """
    try:
        event_rows, fight_rows = scrape_ufc_events()
        save_workbook(event_rows, fight_rows, WORKBOOK_FILE)
        print(f"Saved {len(event_rows)} events and {len(fight_rows)} fights to {WORKBOOK_FILE}")
        return 0

    except (HTTPError, URLError, TimeoutError, ValueError) as error:
        print(f"Scrape error: {error}")
    except OSError as error:
        print(f"File error: {error}")
    except Exception as error:
        print(f"Unexpected error: {error}")

    return 1


if __name__ == "__main__":
    sys.exit(main())
