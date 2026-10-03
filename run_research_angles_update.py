"""
Generate OCTANT research angles from pasted markdown notes.

This script is the admin-facing wrapper for Oracle research:
1. Accept markdown notes from a file, stdin, or an interactive paste prompt.
2. Save those notes into output/research-ai-input/latest_research_notes.md.
3. Run the existing Oracle AI generator.
4. Publish the newest JSON to active-research-angles.json for the backend API.

Interactive use:
    python3 run_research_angles_update.py

Then paste the markdown notes and type END on its own line.
"""

from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
import subprocess
import sys
from runner_state import workbook_rows

try:
    from openpyxl import load_workbook
except ImportError:  # pragma: no cover - handled with a clear terminal warning.
    load_workbook = None


PROJECT_ROOT = Path(__file__).resolve().parent
INPUT_DIR = PROJECT_ROOT / "output" / "research-ai-input"
ACTIVE_INPUT_PATH = INPUT_DIR / "latest_research_notes.md"
ODDS_WORKBOOK_PATH = PROJECT_ROOT / "output" / "sportsbook_odds_hub.xlsx"
ACTIVE_ODDS_CONTEXT_PATH = INPUT_DIR / "latest_sportsbook_lines.json"


def stringify(value: object) -> str:
    """Convert spreadsheet values into clean strings for JSON context."""
    if value is None:
        return ""
    return str(value).strip()


def normalize_odds(value: object) -> str:
    """Keep American odds readable while preserving TBD/no-odds markers."""
    text = stringify(value)
    if not text:
        return "TBD"

    try:
        number = int(float(text))
    except ValueError:
        return text

    if number == -100000:
        return "-100000"
    if number > 0:
        return f"+{number}"
    return str(number)


def build_sportsbook_context() -> list[dict[str, str]]:
    """Flatten sportsbook_odds_hub.xlsx into per-fighter line rows for Oracle."""
    if not ODDS_WORKBOOK_PATH.exists():
        print(f"[WARN] Sportsbook odds workbook not found: {ODDS_WORKBOOK_PATH.relative_to(PROJECT_ROOT)}")
        return []

    if load_workbook is None:
        print("[WARN] openpyxl is not installed, so sportsbook odds context was skipped.")
        return []

    workbook = load_workbook(ODDS_WORKBOOK_PATH, data_only=True, read_only=True)
    lines: list[dict[str, str]] = []

    for sheet_name in workbook.sheetnames:
        worksheet = workbook[sheet_name]
        rows = worksheet.iter_rows(values_only=True)
        headers = [stringify(header) for header in next(rows, ())]

        for values in rows:
            row = {headers[index]: values[index] for index in range(min(len(headers), len(values))) if headers[index]}
            if not row:
                continue

            shared = {
                "sheet": sheet_name,
                "eventId": stringify(row.get("event_id")),
                "eventName": stringify(row.get("event_name")),
                "fightId": stringify(row.get("fight_id")),
                "fightName": stringify(row.get("fight_name")),
                "commenceTime": stringify(row.get("commence_time")),
                "sportsbook": stringify(row.get("sportsbook")),
                "marketType": stringify(row.get("market_type")),
                "apiEventId": stringify(row.get("api_event_id")),
                "matchStatus": stringify(row.get("match_status")),
                "lastUpdated": stringify(row.get("last_updated")),
                "source": "sportsbook_odds_hub.xlsx",
            }

            fighter_a = stringify(row.get("fighter_a"))
            fighter_b = stringify(row.get("fighter_b"))
            if not fighter_a or not fighter_b:
                continue

            lines.append({
                **shared,
                "fighterName": fighter_a,
                "opponentName": fighter_b,
                "odds": normalize_odds(row.get("fighter_a_odds")),
            })
            lines.append({
                **shared,
                "fighterName": fighter_b,
                "opponentName": fighter_a,
                "odds": normalize_odds(row.get("fighter_b_odds")),
            })

    return lines


def write_sportsbook_context() -> None:
    """Save the latest sportsbook context for the Node Oracle sender."""
    lines = build_sportsbook_context()
    payload = {
        "sourceWorkbook": "output/sportsbook_odds_hub.xlsx",
        "lineCount": len(lines),
        "lines": lines,
    }
    ACTIVE_ODDS_CONTEXT_PATH.write_text(f"{json.dumps(payload, indent=2)}\n", encoding="utf-8")
    print(f"[OK] Sportsbook odds context saved: {ACTIVE_ODDS_CONTEXT_PATH.relative_to(PROJECT_ROOT)}")
    print(f"[OK] Sportsbook odds context rows: {len(lines)}")


def read_interactive_markdown() -> str:
    """Prompt the admin to paste markdown until END is entered."""
    print("\nPaste the full betting notes markdown below.")
    print("When finished, type END on its own line and press Enter.\n")

    lines: list[str] = []
    while True:
        try:
            line = input()
        except EOFError:
            break

        if line.strip() == "END":
            break

        lines.append(line)

    return "\n".join(lines).strip()


def read_markdown(args: argparse.Namespace) -> str:
    """Read markdown from --markdown-file, stdin, or the paste prompt."""
    if args.markdown_file:
        return Path(args.markdown_file).read_text(encoding="utf-8").strip()

    if not sys.stdin.isatty():
        return sys.stdin.read().strip()

    return read_interactive_markdown()


def run_node_step(label: str, script_path: Path, env: dict[str, str]) -> bool:
    """Run one existing Node/Oracle script."""
    print(f"\n[RUN] {label}")
    print(f"      node {script_path.relative_to(PROJECT_ROOT)}")

    result = subprocess.run(
        ["node", str(script_path)],
        cwd=PROJECT_ROOT,
        env=env,
        check=False,
    )

    if result.returncode != 0:
        print(f"\n[ERROR] {label} failed with exit code {result.returncode}.")
        return False

    print(f"[OK] {label} complete.")
    return True


def main() -> int:
    """Run the pasted-note Oracle update flow."""
    parser = argparse.ArgumentParser(description="Generate OCTANT research angles from markdown notes.")
    parser.add_argument("--markdown-file", help="Optional path to a markdown file to use instead of paste input.")
    parser.add_argument("--event", help="Optional event name override, for example 'UFC Fight Night: Song vs. Figueiredo'.")
    parser.add_argument("--event-id", help="Stable event ID selected in Admin Ops.")
    args = parser.parse_args()

    print("=" * 72)
    print("OCTANT ORACLE RESEARCH UPDATE")
    print("=" * 72)

    markdown = read_markdown(args)
    if not markdown:
        print("[ERROR] No markdown text was provided.")
        return 1

    expected_fights = []
    if args.event_id:
        event = next((row for row in workbook_rows("events") if row.get("event_id") == args.event_id), None)
        if not event:
            print("[ERROR] Selected event was not found. Refresh card data first.")
            return 1
        args.event = event["event_name"]
        expected_fights = [f'{row.get("fighter_a", "")} vs {row.get("fighter_b", "")}' for row in workbook_rows("fights") if row.get("event_id") == args.event_id]
        if not expected_fights:
            print("[ERROR] Selected event has no collected fights. Refresh card data first.")
            return 1
    INPUT_DIR.mkdir(parents=True, exist_ok=True)
    ACTIVE_INPUT_PATH.write_text(f"{markdown}\n", encoding="utf-8")
    print(f"[OK] Research markdown saved: {ACTIVE_INPUT_PATH.relative_to(PROJECT_ROOT)}")
    write_sportsbook_context()

    env = os.environ.copy()
    env["EVENT_RESEARCH_MD_PATH"] = str(ACTIVE_INPUT_PATH.relative_to(PROJECT_ROOT))
    env["RESEARCH_ODDS_JSON_PATH"] = str(ACTIVE_ODDS_CONTEXT_PATH.relative_to(PROJECT_ROOT))
    if args.event:
        env["RESEARCH_EVENT_NAME"] = args.event
    if args.event_id:
        env["RESEARCH_EVENT_ID"] = args.event_id
        env["RESEARCH_EXPECTED_FIGHTS"] = json.dumps(expected_fights)
    manifest = INPUT_DIR / "generated_output_path.txt"
    manifest.unlink(missing_ok=True)
    env["RESEARCH_OUTPUT_MANIFEST"] = str(manifest)

    generate_ok = run_node_step(
        "Generate research angles JSON through n8n",
        PROJECT_ROOT / "oracle" / "generate-research-ai-results.js",
        env,
    )
    if not generate_ok:
        print("[STOP] Research JSON was not published because generation failed.")
        return 1

    env["RESEARCH_PUBLISH_SOURCE"] = manifest.read_text(encoding="utf8").strip()
    publish_ok = run_node_step(
        "Publish active research JSON for API",
        PROJECT_ROOT / "oracle" / "publish-research-api-result.js",
        env,
    )
    if not publish_ok:
        return 1

    print("\n[OK] OCTANT Oracle research update complete.")
    print("Updated:")
    print("- output/research-ai-input/latest_research_notes.md")
    print("- output/research-ai-result/active-research-angles.json")
    print("- output/research-ai-result/active-research-angles.md")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
