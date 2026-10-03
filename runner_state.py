"""File-backed jobs and event readiness shared by HTTP runner and scheduler."""
from datetime import datetime, timezone, timedelta
from pathlib import Path
import fcntl
import json
import os
import re
import signal
import subprocess
import unicodedata
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent
LOG_DIR = ROOT / "output" / "admin-runner-logs"


def utc_now():
    return datetime.now(timezone.utc).isoformat()


def atomic_json(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(path.name + f".{os.getpid()}.tmp")
    temporary.write_text(json.dumps(data, indent=2) + "\n", encoding="utf8")
    temporary.replace(path)


def acquire_lock():
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    handle = (LOG_DIR / "pipeline.lock").open("a")
    try:
        fcntl.flock(handle, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except BlockingIOError:
        handle.close()
        return None
    return handle


def read_job(job_id):
    if not re.fullmatch(r"[0-9a-f]{12}", job_id):
        return None
    try:
        return json.loads((LOG_DIR / f"{job_id}.json").read_text())
    except FileNotFoundError:
        return None


def recent_jobs():
    jobs = []
    for path in sorted(LOG_DIR.glob("????????????.json"), key=lambda p: p.stat().st_mtime, reverse=True)[:20]:
        try:
            jobs.append(json.loads(path.read_text()))
        except (OSError, ValueError):
            continue
    return jobs


def workbook_rows(sheet):
    path = ROOT / "output" / "octant_data_hub.xlsx"
    if not path.exists():
        return []
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet not in workbook.sheetnames:
            return []
        rows = workbook[sheet].iter_rows(values_only=True)
        headers = next(rows, [])
        return [dict(zip(headers, values)) for values in rows]
    finally:
        workbook.close()


def fight_key(value):
    value = unicodedata.normalize("NFKD", value or "").encode("ascii", "ignore").decode().lower()
    parts = re.split(r"\s+vs\.?\s+", value)
    return "|".join(sorted(re.sub(r"[^a-z0-9]", "", part) for part in parts))


def current_events():
    now = datetime.now(timezone.utc)
    statuses = {row["event_id"]: row for row in workbook_rows("event_status")}
    events = []
    for row in workbook_rows("events"):
        raw = row.get("card_start_datetime") or row.get("main_card_start_datetime") or str(row.get("event_date") or "")
        try:
            start = datetime.fromisoformat(str(raw).replace("Z", "+00:00"))
            if start.tzinfo is None:
                start = start.replace(tzinfo=timezone.utc)
        except ValueError:
            continue
        if start + timedelta(hours=24) <= now:
            continue
        events.append({**row, "event_status": statuses.get(row["event_id"], {}).get("event_status", "upcoming"), "_start": start})
    return sorted(events, key=lambda row: row["_start"])


def event_readiness():
    events = current_events()[:3]
    fights = workbook_rows("fights")
    output = []
    research_dir = ROOT / "output" / "research-ai-result"
    for event in events:
        expected = {fight_key(f'{fight.get("fighter_a", "")} vs {fight.get("fighter_b", "")}') for fight in fights if fight.get("event_id") == event["event_id"]}
        matched = set()
        latest = None
        for path in research_dir.glob("*.json"):
            try:
                data = json.loads(path.read_text())
            except (OSError, ValueError):
                continue
            if data.get("eventId") != event["event_id"] or not data.get("publishedAt"):
                continue
            valid = {fight_key(row.get("fight")) for row in data.get("fights", []) if row.get("status") == "processed" and isinstance(row.get("aiResult"), dict) and (row["aiResult"].get("researchAngles") or row["aiResult"].get("topLean"))}
            if len(valid & expected) > len(matched):
                matched = valid & expected
                latest = data.get("createdAt")
        intel_dir = ROOT / "output" / "fight-intel-result"
        for path in intel_dir.glob("*.json"):
            try:
                data = json.loads(path.read_text())
            except (OSError, ValueError):
                continue
            if (data.get("event") or {}).get("event_id") != event["event_id"] or not data.get("publishedAt"):
                continue
            valid = {fight_key(f'{row.get("fighter_a", "")} vs {row.get("fighter_b", "")}') for row in data.get("fights", []) if row.get("best_bet") or row.get("research_notes") or row.get("prop_angles")}
            matched |= valid & expected
            latest = data.get("publishedAt") or latest
        count = len(matched)
        matchups = [f'{fight.get("fighter_a", "")} vs {fight.get("fighter_b", "")}' for fight in fights if fight.get("event_id") == event["event_id"]]
        output.append({"matchups": matchups, "eventId": event["event_id"], "eventName": event["event_name"], "eventDate": str(event["event_date"]), "fightCount": len(expected), "researchedFights": count, "researchStatus": "complete" if expected and count == len(expected) else "incomplete" if count else "missing", "researchUpdatedAt": latest})
    return output


def run_command(command, *, output, input_text="", timeout=3600):
    process = subprocess.Popen(command, cwd=ROOT, stdin=subprocess.PIPE, stdout=output, stderr=subprocess.STDOUT, text=True, start_new_session=True)
    try:
        process.communicate(input=input_text, timeout=timeout)
    except subprocess.TimeoutExpired:
        os.killpg(process.pid, signal.SIGTERM)
        try:
            process.wait(timeout=5)
        except subprocess.TimeoutExpired:
            os.killpg(process.pid, signal.SIGKILL)
            process.wait()
        raise
    return process.returncode
