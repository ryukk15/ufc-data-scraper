"""
Generate OCTANT fight intel from a pasted best-bet article or analyst notes.

This script is the admin-facing wrapper for the Fight Intel Extractor:
1. Accept raw article text from a file, stdin, or an interactive paste prompt.
2. Send the text to the n8n Fight Intel Extractor webhook.
3. Show a terminal review summary of every extracted fight.
4. Ask for confirmation before publishing.
5. Publish the JSON to output/fight-intel-result/active-fight-intel.json
   so the backend API can serve it at /api/fight-intel.

Interactive use:
    python3 run_fight_intel_update.py

Then paste the article text and type END on its own line.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import urllib.error
import urllib.request
from datetime import datetime, timezone
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent
OUTPUT_DIR = PROJECT_ROOT / "output" / "fight-intel-result"
ACTIVE_JSON_PATH = OUTPUT_DIR / "active-fight-intel.json"

DEFAULT_WEBHOOK_URL = "https://n8n.octantintel.com/webhook/fight-intel-extractor"


def webhook_url() -> str:
    return os.environ.get("FIGHT_INTEL_WEBHOOK_URL", "").strip() or DEFAULT_WEBHOOK_URL


def slugify(value: str) -> str:
    text = re.sub(r"[^a-z0-9]+", "-", value.lower()).strip("-")
    return text or "fight-intel"


def read_interactive_text() -> str:
    print("\nPaste the full article / analyst notes text below.")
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


def read_text(args: argparse.Namespace) -> str:
    if args.text_file:
        return Path(args.text_file).read_text(encoding="utf-8").strip()

    if not sys.stdin.isatty():
        return sys.stdin.read().strip()

    return read_interactive_text()


def post_to_extractor(text: str, event: str) -> dict:
    payload = json.dumps(
        {
            "text": text,
            "event": event,
            "requestedAt": datetime.now(timezone.utc).isoformat(),
            "source": "run_fight_intel_update.py",
        }
    ).encode("utf-8")

    request = urllib.request.Request(
        webhook_url(),
        data=payload,
        headers={
            "Content-Type": "application/json",
            "User-Agent": "octant-fight-intel/1.0",
            "Accept": "application/json",
        },
        method="POST",
    )

    with urllib.request.urlopen(request, timeout=600) as response:
        body = response.read().decode("utf-8")

    parsed = json.loads(body)

    # Unwrap common n8n output shapes.
    candidates = [parsed]
    if isinstance(parsed, dict):
        for key in ("payload", "output", "json", "data", "result"):
            candidates.append(parsed.get(key))
    if isinstance(parsed, list) and parsed:
        first = parsed[0]
        candidates.append(first)
        if isinstance(first, dict):
            for key in ("payload", "output", "json", "data"):
                candidates.append(first.get(key))

    for candidate in candidates:
        if isinstance(candidate, str):
            try:
                candidate = json.loads(candidate)
            except json.JSONDecodeError:
                continue
        if isinstance(candidate, dict) and isinstance(candidate.get("fights"), list):
            return candidate

    raise ValueError(f"Extractor response did not contain a fights array. Raw: {body[:400]}")


def validate(payload: dict) -> list[str]:
    problems: list[str] = []
    fights = payload.get("fights")

    if not isinstance(fights, list) or not fights:
        problems.append("fights array is missing or empty")
        return problems

    for index, fight in enumerate(fights):
        if not isinstance(fight, dict):
            problems.append(f"fight #{index + 1} is not an object")
            continue
        for field in ("fight_id", "fight", "fighter_a", "fighter_b"):
            if not fight.get(field):
                problems.append(f"fight #{index + 1} missing {field}")

    return problems


def print_review(payload: dict) -> None:
    event = payload.get("event") or {}
    fights = payload.get("fights") or []
    notes = payload.get("extraction_notes") or {}

    print("\n" + "=" * 72)
    print("FIGHT INTEL REVIEW")
    print("=" * 72)
    print(f"Event:  {event.get('event_name') or 'Unknown'}")
    print(f"Fights: {len(fights)}")
    print("-" * 72)

    for fight in fights:
        analytics = fight.get("analytics") or {}
        best_bet = fight.get("best_bet") or {}
        position = fight.get("article_position") or {}

        confidence = analytics.get("confidence_rating")
        confidence_text = f"{confidence}/10" if isinstance(confidence, (int, float)) else "n/a"

        print(f"\n  {fight.get('fight')}")
        print(f"    interest: {analytics.get('betting_interest', 'Unknown')}  "
              f"confidence: {confidence_text}  "
              f"volatility: {analytics.get('fight_volatility', 'Unknown')}")

        if best_bet.get("bet"):
            print(f"    best bet: {best_bet.get('bet')} "
                  f"{best_bet.get('odds') or ''} "
                  f"({best_bet.get('sportsbook') or 'no book'})")
        else:
            print("    best bet: none")

        if position.get("article_pick"):
            print(f"    pick:     {position.get('article_pick')}")

        risk_flags = fight.get("risk_flags") or []
        if risk_flags:
            print(f"    risks:    {', '.join(risk_flags[:4])}")

    warnings = notes.get("warnings") or []
    missing = notes.get("missing_info") or []
    if warnings:
        print(f"\n  [WARNINGS] {' / '.join(warnings)}")
    if missing:
        print(f"  [MISSING]  {' / '.join(missing)}")

    print("\n" + "=" * 72)


def confirm() -> bool:
    prompt = "Publish this fight intel to the API? [y/n]: "

    # When the article came in over stdin (heredoc/pipe), read the answer
    # from the controlling terminal instead.
    if sys.stdin.isatty():
        ask = input
    else:
        try:
            tty = open("/dev/tty", "r", encoding="utf-8")
        except OSError:
            print("[WARN] No terminal available for confirmation. Re-run with --yes to publish.")
            return False

        def ask(text: str) -> str:
            print(text, end="", flush=True)
            return tty.readline()

    while True:
        answer = ask(prompt).strip().lower()
        if answer in ("y", "yes"):
            return True
        if answer in ("n", "no"):
            return False
        print("Type y or n.")


def main() -> int:
    parser = argparse.ArgumentParser(description="Generate OCTANT fight intel from article text.")
    parser.add_argument("--text-file", help="Optional path to a text/markdown file instead of paste input.")
    parser.add_argument("--event", default="", help="Optional event name, e.g. 'UFC Freedom 250'.")
    parser.add_argument("--yes", action="store_true", help="Skip the confirm prompt and publish immediately.")
    parser.add_argument("--event-id", default="", help="Stable event ID selected in Admin Ops.")
    args = parser.parse_args()
    expected_fights = {}
    if args.event_id:
        from runner_state import workbook_rows, fight_key
        event = next((row for row in workbook_rows("events") if row.get("event_id") == args.event_id), None)
        if not event:
            print("[ERROR] Selected event is unavailable. Refresh card data first.")
            return 1
        args.event = event["event_name"]
        expected_fights = {fight_key(f'{row.get("fighter_a", "")} vs {row.get("fighter_b", "")}'): row["fight_id"] for row in workbook_rows("fights") if row.get("event_id") == args.event_id}

    print("=" * 72)
    print("OCTANT FIGHT INTEL UPDATE")
    print("=" * 72)
    print(f"Webhook: {webhook_url()}")

    text = read_text(args)
    if not text:
        print("[ERROR] No article text was provided.")
        return 1

    print(f"\n[OK] Article text loaded ({len(text)} characters).")
    print("[RUN] Sending to Fight Intel Extractor ... (this can take a minute)")

    try:
        payload = post_to_extractor(text, args.event)
    except urllib.error.URLError as error:
        print(f"[ERROR] Could not reach the extractor webhook: {error}")
        return 1
    except (ValueError, json.JSONDecodeError) as error:
        print(f"[ERROR] {error}")
        return 1

    problems = validate(payload)
    if problems:
        print("\n[ERROR] Extraction failed validation:")
        for problem in problems:
            print(f"  - {problem}")
        return 1

    if args.event_id:
        payload["event"] = {**(payload.get("event") or {}), "event_id": args.event_id, "event_name": args.event}
        for fight in payload.get("fights", []):
            key = fight_key(f'{fight.get("fighter_a", "")} vs {fight.get("fighter_b", "")}')
            if key not in expected_fights:
                print("[ERROR] Extracted matchup is outside the selected card. Nothing published.")
                return 1
            fight["fight_id"] = expected_fights[key]
    print_review(payload)

    if not args.yes and not confirm():
        print("[SKIP] Not published. Nothing was changed.")
        return 0

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    event_name = (payload.get("event") or {}).get("event_name") or args.event or "fight-intel"
    archive_path = OUTPUT_DIR / f"{slugify(str(event_name))}-fight-intel.json"

    published = {
        "publishedAt": datetime.now(timezone.utc).isoformat(),
        **payload,
    }

    from runner_state import atomic_json
    atomic_json(archive_path, published)
    atomic_json(ACTIVE_JSON_PATH, published)
    if args.event_id:
        atomic_json(OUTPUT_DIR / f"event-{args.event_id}.json", published)

    print(f"[OK] Archive saved: {archive_path.relative_to(PROJECT_ROOT)}")
    print(f"[OK] Active fight intel published: {ACTIVE_JSON_PATH.relative_to(PROJECT_ROOT)}")
    print("\nThe backend API can now serve this file at /api/fight-intel.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
