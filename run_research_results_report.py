"""
Run the OCTANT research results report.

Use this after an event has results in octant_data_hub.xlsx.
It grades the active research angles JSON against the final fight results and writes
a markdown report into the OCTANT RESEARCH-RESULT folder.
"""

from pathlib import Path
import subprocess
import sys


PROJECT_ROOT = Path(__file__).resolve().parent


def main() -> int:
    """Run the existing Oracle research grading report."""
    print("=" * 72)
    print("OCTANT RESEARCH RESULTS REPORT")
    print("=" * 72)
    print("[RUN] Grade active research angles against final event results")

    from event_reports import refresh_reports
    print(f"[OK] Updated {refresh_reports()} persisted event reports.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
