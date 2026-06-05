"""
Run the OCTANT card data update.

This is the simple admin-facing wrapper for the full V1 data pipeline:
- UFC card/event/fight data
- live results
- sportsbook latest odds
- sportsbook odds history snapshots
- Style Clash AI scores
"""

from pathlib import Path
import subprocess
import sys


PROJECT_ROOT = Path(__file__).resolve().parent


def main() -> int:
    """Run the existing V1 pipeline from the project root."""
    print("=" * 72)
    print("OCTANT CARD DATA UPDATE")
    print("=" * 72)
    print("[RUN] Main card / odds / live results / Style Clash pipeline")

    result = subprocess.run(
        [sys.executable, str(PROJECT_ROOT / "run_v1_pipeline.py")],
        cwd=PROJECT_ROOT,
        check=False,
    )

    if result.returncode != 0:
        print("\n[ERROR] OCTANT card data update failed.")
        return result.returncode

    print("\n[OK] OCTANT card data update complete.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
