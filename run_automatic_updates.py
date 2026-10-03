"""Called every five minutes by cron; only due work runs. No research is fabricated."""
from datetime import datetime, timezone, timedelta
import json
import os
import subprocess
import sys
from uuid import uuid4
from runner_state import ROOT, LOG_DIR, acquire_lock, atomic_json, current_events, utc_now, run_command
from script_runner_server import load_dotenv
from event_reports import refresh_reports

STATE_PATH = ROOT / "output" / "automatic-update-state.json"


def main():
    load_dotenv()
    lock = acquire_lock()
    if not lock:
        print("An update is running; skip this tick.")
        return 0
    try:
        refresh_reports()
        try:
            state = json.loads(STATE_PATH.read_text())
        except FileNotFoundError:
            state = {}
        now = datetime.now(timezone.utc)
        events = current_events()
        near_event = any(row["_start"] - timedelta(hours=6) <= now <= row["_start"] + timedelta(hours=18) for row in events)
        def due(key, seconds):
            value = state.get(key)
            last_attempt = state.get(key + "_attempt")
            retry_ready = not last_attempt or (now - datetime.fromisoformat(last_attempt)).total_seconds() >= min(seconds, 1800)
            return retry_ready and (not value or (now - datetime.fromisoformat(value)).total_seconds() >= seconds)
        steps = []
        if due("cards", 6 * 3600) or not events:
            steps.append(("cards", [sys.executable, "run_all.py"]))
        elif near_event and due("results", 300):
            steps.append(("results", [sys.executable, "src/live_results_collector.py"]))
        # Quota-conscious default; change interval after checking the odds API plan.
        if due("odds", int(os.environ.get("OCTANT_ODDS_INTERVAL_SECONDS", "21600"))):
            steps.append(("odds", [sys.executable, "src/odds_api_collector.py"]))
        if events:
            next_id = events[0]["event_id"]
            style_attempt = state.get("style_attempt")
            style_retry_ready = not style_attempt or (now - datetime.fromisoformat(style_attempt)).total_seconds() >= 1800
            if style_retry_ready and (state.get("style_event") != next_id or due("style", 24 * 3600)):
                steps.append(("style", [sys.executable, "src/ai_analysis_runner.py"]))
        if not steps:
            refresh_reports()
            return 0
        job = {"jobId": uuid4().hex[:12], "script": "automatic_update", "status": "running", "startedAt": utc_now(), "steps": []}
        path = LOG_DIR / f'{job["jobId"]}.json'
        atomic_json(path, job)
        failed = False
        with (LOG_DIR / f'{job["jobId"]}.log').open("w") as log:
            for key, command in steps:
                state[key + "_attempt"] = utc_now()
                atomic_json(STATE_PATH, state)
                try:
                    success = run_command(command, output=log, timeout=900) == 0
                except Exception as error:
                    log.write(f"{key}: {error}\n")
                    success = False
                job["steps"].append({"step": key, "ok": success})
                if success:
                    state[key] = utc_now()
                    if key == "style" and events:
                        refreshed_events = current_events()
                        if refreshed_events:
                            state["style_event"] = refreshed_events[0]["event_id"]
                    if key == "cards":
                        state["results"] = state[key]
                    atomic_json(STATE_PATH, state)
                else:
                    failed = True
                atomic_json(path, job)
        refresh_reports()
        job.update(status="failed" if failed else "succeeded", finishedAt=utc_now())
        atomic_json(path, job)
        return 1 if failed else 0
    finally:
        lock.close()


if __name__ == "__main__":
    raise SystemExit(main())
