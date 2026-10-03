"""Authenticated asynchronous jobs for OCTANT. Run on Belfry behind the API proxy."""
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import hmac
import json
import os
from pathlib import Path
import subprocess
import sys
import threading
from urllib.parse import urlparse
from uuid import uuid4
from runner_state import ROOT, LOG_DIR, acquire_lock, atomic_json, event_readiness, read_job, recent_jobs, utc_now, run_command


def load_dotenv():
    env_path = ROOT / ".env"
    if env_path.exists():
        for line in env_path.read_text().splitlines():
            if line.strip() and not line.lstrip().startswith("#") and "=" in line:
                key, value = line.split("=", 1)
                os.environ.setdefault(key.strip(), value.strip().strip("\"'"))


load_dotenv()
SCRIPT_COMMANDS = {
    "card_data_update": [sys.executable, str(ROOT / "run_card_data_update.py")],
    "research_angles_update": [sys.executable, str(ROOT / "run_research_angles_update.py")],
    "research_results_report": [sys.executable, str(ROOT / "run_research_results_report.py")],
    "fight_intel_update": [sys.executable, str(ROOT / "run_fight_intel_update.py"), "--yes"],
}


def execute_job(job, markdown, lock):
    job_path = LOG_DIR / f'{job["jobId"]}.json'
    command = list(SCRIPT_COMMANDS[job["script"]])
    if job.get("event") and job["script"] in {"research_angles_update", "fight_intel_update"}:
        command += ["--event", job["event"]]
    if job.get("eventId") and job["script"] in {"research_angles_update", "fight_intel_update"}:
        command += ["--event-id", job["eventId"]]
    try:
        job.update(status="running", startedAt=utc_now())
        atomic_json(job_path, job)
        with (LOG_DIR / f'{job["jobId"]}.log').open("w") as log:
            exit_code = run_command(command, output=log, input_text=markdown or "")
        job.update(status="succeeded" if exit_code == 0 else "failed", exitCode=exit_code)
        if exit_code == 0:
            from event_reports import refresh_reports
            refresh_reports()
    except Exception as error:
        job.update(status="failed", error=str(error))
    finally:
        job["finishedAt"] = utc_now()
        atomic_json(job_path, job)
        lock.close()


def submit_job(script, event="", markdown="", event_id=""):
    lock = acquire_lock()
    if lock is None:
        return None
    job = {"jobId": uuid4().hex[:12], "script": script, "event": event, "eventId": event_id, "status": "queued", "requestedAt": utc_now()}
    try:
        atomic_json(LOG_DIR / f'{job["jobId"]}.json', job)
        threading.Thread(target=execute_job, args=(job, markdown, lock), daemon=True).start()
    except Exception:
        lock.close()
        raise
    return job


def respond(handler, status, payload):
    body = json.dumps(payload).encode()
    handler.send_response(status)
    handler.send_header("Content-Type", "application/json")
    handler.send_header("Cache-Control", "no-store")
    handler.send_header("Content-Length", str(len(body)))
    handler.end_headers()
    handler.wfile.write(body)


class ScriptRunnerHandler(BaseHTTPRequestHandler):
    def authorized(self):
        secret = os.environ.get("OCTANT_SCRIPT_RUNNER_SECRET", "")
        return bool(secret) and hmac.compare_digest(self.headers.get("Authorization", ""), f"Bearer {secret}")

    def do_GET(self):
        path = urlparse(self.path).path
        if path == "/health":
            return respond(self, 200, {"ok": True, "service": "octant-script-runner"})
        if not self.authorized():
            return respond(self, 401, {"error": "Runner auth failed."})
        if path == "/api/octant/status":
            try:
                events = event_readiness()
                return respond(self, 200, {"events": events, "dataStale": not events, "jobs": recent_jobs()})
            except Exception as error:
                return respond(self, 503, {"error": f"Could not read pipeline state: {error}"})
        if path.startswith("/api/octant/jobs/"):
            job = read_job(path.rsplit("/", 1)[-1])
            if not job:
                return respond(self, 404, {"error": "Job not found."})
            log_path = LOG_DIR / f'{job["jobId"]}.log'
            if log_path.exists():
                with log_path.open("rb") as handle:
                    handle.seek(max(0, log_path.stat().st_size - 12000))
                    job["logTail"] = handle.read().decode("utf8", errors="replace")
            return respond(self, 200, job)
        return respond(self, 404, {"error": "Not found."})

    def do_POST(self):
        if urlparse(self.path).path not in {"/api/octant/run-script", "/run-script"}:
            return respond(self, 404, {"error": "Not found."})
        if not self.authorized():
            return respond(self, 401, {"error": "Runner auth failed."})
        try:
            length = int(self.headers.get("Content-Length", "0"))
            if not 0 < length <= 1_000_000:
                return respond(self, 413, {"error": "Request must be between 1 byte and 1 MB."})
            payload = json.loads(self.rfile.read(length))
            if not isinstance(payload, dict):
                raise ValueError()
        except (ValueError, UnicodeDecodeError):
            return respond(self, 400, {"error": "Invalid JSON body."})
        script = payload.get("script")
        if not isinstance(script, str) or script not in SCRIPT_COMMANDS:
            return respond(self, 400, {"error": "Unknown script."})
        markdown, event, event_id = (payload.get(key, "") for key in ("markdown", "event", "eventId"))
        if not all(isinstance(value, str) for value in (markdown, event, event_id)):
            return respond(self, 400, {"error": "Notes and event fields must be text."})
        if script in {"research_angles_update", "fight_intel_update"} and not markdown.strip():
            return respond(self, 400, {"error": "Paste research markdown first."})
        if script in {"research_angles_update", "fight_intel_update"} and not event_id:
            return respond(self, 400, {"error": "Select the event for these notes."})
        job = submit_job(script, event, markdown, event_id)
        if not job:
            return respond(self, 409, {"error": "Another update is running. Wait for it to finish before submitting."})
        return respond(self, 202, job)


def main():
    if not os.environ.get("OCTANT_SCRIPT_RUNNER_SECRET"):
        print("Missing OCTANT_SCRIPT_RUNNER_SECRET")
        return 1
    # Recover jobs left unfinished by a previous service restart.
    lock = acquire_lock()
    if lock:
        for job in recent_jobs():
            if job.get("status") in {"queued", "running"}:
                job.update(status="interrupted", finishedAt=utc_now(), error="Runner restarted. Review logs and retry.")
                atomic_json(LOG_DIR / f'{job["jobId"]}.json', job)
        lock.close()
    ThreadingHTTPServer((os.environ.get("OCTANT_RUNNER_HOST", "127.0.0.1"), int(os.environ.get("PORT", "8080"))), ScriptRunnerHandler).serve_forever()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
