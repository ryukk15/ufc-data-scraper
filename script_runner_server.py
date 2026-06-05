"""
Tiny OCTANT admin script runner.

Run this on the backend server that has access to ufc-stat-scraper.
The Vercel frontend calls this server from /api/admin/scripts.

Environment:
    OCTANT_SCRIPT_RUNNER_SECRET=use-the-same-secret-as-vercel
    PORT=8080

Start:
    python3 script_runner_server.py
"""

from __future__ import annotations

from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
import os
from pathlib import Path
import subprocess
import sys
import threading
from datetime import datetime, timezone
from uuid import uuid4


PROJECT_ROOT = Path(__file__).resolve().parent
LOG_DIR = PROJECT_ROOT / "output" / "admin-runner-logs"


def load_dotenv() -> None:
    """Load simple KEY=value pairs from .env when environment values are absent."""
    env_path = PROJECT_ROOT / ".env"
    if not env_path.exists():
        return

    for raw_line in env_path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue

        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip("\"'")
        os.environ.setdefault(key, value)


load_dotenv()
RUNNER_SECRET = os.environ.get("OCTANT_SCRIPT_RUNNER_SECRET", "")
PORT = int(os.environ.get("PORT", "8080"))

SCRIPT_COMMANDS = {
    "card_data_update": [sys.executable, str(PROJECT_ROOT / "run_card_data_update.py")],
    "research_angles_update": [sys.executable, str(PROJECT_ROOT / "run_research_angles_update.py")],
    "research_results_report": [sys.executable, str(PROJECT_ROOT / "run_research_results_report.py")],
}


def utc_now() -> str:
    """Return a compact UTC timestamp."""
    return datetime.now(timezone.utc).isoformat()


def safe_json(handler: BaseHTTPRequestHandler, status: int, payload: dict) -> None:
    """Write a JSON response."""
    body = json.dumps(payload, indent=2).encode("utf-8")
    handler.send_response(status)
    handler.send_header("Content-Type", "application/json")
    handler.send_header("Content-Length", str(len(body)))
    handler.end_headers()
    handler.wfile.write(body)


def auth_ok(handler: BaseHTTPRequestHandler) -> bool:
    """Check the bearer token sent by Vercel."""
    if not RUNNER_SECRET:
        return False

    expected = f"Bearer {RUNNER_SECRET}"
    return handler.headers.get("Authorization", "") == expected


def run_job(job_id: str, script: str, event_name: str, markdown: str) -> None:
    """Run one OCTANT command in the background and write a log file."""
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    log_path = LOG_DIR / f"{job_id}-{script}.log"
    command = list(SCRIPT_COMMANDS[script])

    if script == "research_angles_update" and event_name:
        command.extend(["--event", event_name])

    started = utc_now()
    with log_path.open("w", encoding="utf-8") as log_file:
        log_file.write("=" * 72 + "\n")
        log_file.write(f"OCTANT ADMIN JOB\n")
        log_file.write(f"job_id: {job_id}\n")
        log_file.write(f"script: {script}\n")
        log_file.write(f"started: {started}\n")
        log_file.write(f"command: {' '.join(command)}\n")
        log_file.write("=" * 72 + "\n\n")
        log_file.flush()

        result = subprocess.run(
            command,
            cwd=PROJECT_ROOT,
            input=markdown if script == "research_angles_update" else None,
            text=True,
            stdout=log_file,
            stderr=subprocess.STDOUT,
            check=False,
        )

        log_file.write("\n" + "=" * 72 + "\n")
        log_file.write(f"finished: {utc_now()}\n")
        log_file.write(f"exit_code: {result.returncode}\n")


class ScriptRunnerHandler(BaseHTTPRequestHandler):
    """HTTP handler for OCTANT admin script requests."""

    def log_message(self, format: str, *args) -> None:  # noqa: A003
        """Keep default server logs compact."""
        print(f"[runner] {self.address_string()} - {format % args}")

    def do_GET(self) -> None:  # noqa: N802
        if self.path == "/health":
            safe_json(
                self,
                200,
                {
                    "ok": True,
                    "service": "octant-script-runner",
                    "time": utc_now(),
                    "scripts": sorted(SCRIPT_COMMANDS.keys()),
                },
            )
            return

        safe_json(self, 404, {"error": "Not found."})

    def do_POST(self) -> None:  # noqa: N802
        if self.path not in {"/api/octant/run-script", "/run-script"}:
            safe_json(self, 404, {"error": "Not found."})
            return

        if not auth_ok(self):
            safe_json(self, 401, {"error": "Runner auth failed."})
            return

        content_length = int(self.headers.get("Content-Length", "0"))
        raw_body = self.rfile.read(content_length).decode("utf-8")

        try:
            payload = json.loads(raw_body or "{}")
        except json.JSONDecodeError:
            safe_json(self, 400, {"error": "Invalid JSON body."})
            return

        script = payload.get("script")
        if script not in SCRIPT_COMMANDS:
            safe_json(self, 400, {"error": "Unknown script.", "script": script})
            return

        markdown = str(payload.get("markdown") or "")
        event_name = str(payload.get("event") or "")
        if script == "research_angles_update" and not markdown.strip():
            safe_json(self, 400, {"error": "Research markdown is required for ORACLE_RESEARCH."})
            return

        job_id = uuid4().hex[:12]
        thread = threading.Thread(
            target=run_job,
            args=(job_id, script, event_name, markdown),
            daemon=True,
        )
        thread.start()

        safe_json(
            self,
            202,
            {
                "ok": True,
                "message": "Job started.",
                "jobId": job_id,
                "script": script,
                "logPath": str(LOG_DIR / f"{job_id}-{script}.log"),
                "startedAt": utc_now(),
            },
        )


def main() -> int:
    if not RUNNER_SECRET:
        print("[ERROR] Missing OCTANT_SCRIPT_RUNNER_SECRET.")
        print("Set it on the backend server before starting the runner.")
        return 1

    LOG_DIR.mkdir(parents=True, exist_ok=True)
    server = ThreadingHTTPServer(("0.0.0.0", PORT), ScriptRunnerHandler)
    print("=" * 72)
    print("OCTANT script runner online")
    print(f"Port: {PORT}")
    print("POST /api/octant/run-script")
    print("GET  /health")
    print("=" * 72)
    server.serve_forever()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
