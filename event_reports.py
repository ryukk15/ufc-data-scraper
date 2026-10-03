"""Persist event cards and published picks so reports survive card rollover."""
from datetime import date, datetime
import json
from runner_state import ROOT, workbook_rows, atomic_json, utc_now, fight_key

REPORT_DIR = ROOT / "output" / "event-reports"


def refresh_reports():
    results = {r.get("fight_id"): r for r in workbook_rows("fight_results")}
    fights = workbook_rows("fights")
    for event in workbook_rows("events"):
        event_id = str(event.get("event_id") or "")
        if not event_id or any(c not in "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_-" for c in event_id):
            continue
        path = REPORT_DIR / f"{event_id}.json"
        previous = json.loads(path.read_text()) if path.exists() else {}
        old_fights = {r["fightId"]: r for r in previous.get("fights", [])}
        research_path = ROOT / "output" / "research-ai-result" / f"event-{event_id}.json"
        research = json.loads(research_path.read_text()) if research_path.exists() else {}
        notes = {fight_key(r.get("fight", "")): r for r in research.get("fights", [])}
        rows = []
        for fight in fights:
            if fight.get("event_id") != event_id:
                continue
            fight_id = str(fight.get("fight_id") or "")
            result = results.get(fight_id, {})
            old = old_fights.get(fight_id, {})
            a, b = str(fight.get("fighter_a") or ""), str(fight.get("fighter_b") or "")
            ai = notes.get(fight_key(f"{a} vs {b}"), {}).get("aiResult") or {}
            ai = ai.get("data", ai)
            final = str(result.get("is_completed") or "").lower() == "yes"
            status = "final" if final else "live" if str(result.get("is_live") or "").lower() == "yes" else "scheduled"
            angles = old.get("angles", []) if old.get("result", {}).get("status") == "final" else ai.get("researchAngles", [])
            fight_result = {"status": status, "winner": result.get("winner") or "", "loser": result.get("loser") or "", "resultMethod": result.get("result_method") or "", "resultDetail": result.get("result_detail") or "", "roundEnded": result.get("round_ended") or "", "timeEnded": result.get("time_ended") or "", "scheduledRounds": 5 if fight.get("card_position") == "Main Event" else 3}
            if not final and old.get("result", {}).get("status") == "final":
                fight_result = old["result"]
            rows.append({"fightId": fight_id, "fighterA": a, "fighterB": b, "result": fight_result, "angles": angles})
        if not rows:
            continue
        for fight_id, old in old_fights.items():
            if old.get("result", {}).get("status") == "final" and not any(r["fightId"] == fight_id for r in rows):
                rows.append(old)
        raw_date = event.get("event_date") or ""
        event_date = raw_date.isoformat()[:10] if isinstance(raw_date, (date, datetime)) else str(raw_date)[:10]
        report = {"eventId": event_id, "eventName": event.get("event_name") or event_id, "eventDate": event_date, "fights": rows}
        if {k: v for k, v in previous.items() if k != "updatedAt"} != report:
            report["updatedAt"] = utc_now()
            atomic_json(path, report)
    return len(list(REPORT_DIR.glob("*.json"))) if REPORT_DIR.exists() else 0


if __name__ == "__main__":
    print(f"Updated event reports: {refresh_reports()}")
