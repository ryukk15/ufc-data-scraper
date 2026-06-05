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

    result = subprocess.run(
        ["node", str(PROJECT_ROOT / "oracle" / "report-research-grades.js")],
        cwd=PROJECT_ROOT,
        check=False,
    )

    if result.returncode != 0:
        print("\n[ERROR] OCTANT research results report failed.")
        return result.returncode

    print("\n[OK] OCTANT research results report complete.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
