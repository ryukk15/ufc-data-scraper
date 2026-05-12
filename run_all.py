"""
Run the full OCTANT data update.

This script runs the scraper first, then the live results collector.
If the scraper fails, the live results collector will not run.
"""

from pathlib import Path
import subprocess
import sys


PROJECT_ROOT = Path(__file__).resolve().parent


def run_script(script_path: Path, label: str) -> bool:
    """Run one Python script and return True if it finished successfully."""
    print(f"\n=== Starting {label} ===")
    print(f"Running: {script_path}")

    result = subprocess.run(
        [sys.executable, str(script_path)],
        cwd=PROJECT_ROOT,
        check=False,
    )

    if result.returncode != 0:
        print(f"\nERROR: {label} failed with exit code {result.returncode}.")
        return False

    print(f"=== Finished {label} ===")
    return True


def main() -> int:
    """Run all OCTANT update steps in order."""
    scraper_ok = run_script(
        PROJECT_ROOT / "src" / "scraper.py",
        "UFC card / odds scraper",
    )

    if not scraper_ok:
        print("\nStopping because scraper.py failed.")
        return 1

    live_results_ok = run_script(
        PROJECT_ROOT / "src" / "live_results_collector.py",
        "live fight results collector",
    )

    if not live_results_ok:
        print("\nERROR: live_results_collector.py failed.")
        return 1

    print("\nOCTANT data update complete.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
