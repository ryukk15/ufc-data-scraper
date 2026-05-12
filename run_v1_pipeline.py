"""
Run the full OCTANT V1 update pipeline.

This runs the existing V1 scripts in order:
1. run_all.py
2. src/odds_api_collector.py
3. src/ai_analysis_runner.py

Each step must finish successfully before the next step starts.
"""

from pathlib import Path
import subprocess
import sys


PROJECT_ROOT = Path(__file__).resolve().parent


def run_step(step_number: int, label: str, command: list[str]) -> bool:
    """Run one pipeline step and return True when it succeeds."""
    print(f"\n[{step_number}/3] Running {label}...")

    result = subprocess.run(
        command,
        cwd=PROJECT_ROOT,
        check=False,
    )

    if result.returncode != 0:
        print(f"\n[ERROR] {label} failed with exit code {result.returncode}.")
        print("[V1 PIPELINE STOPPED]")
        return False

    print(f"[OK] {label} complete.")
    return True


def main() -> int:
    """Run all V1 update steps in order."""
    steps = [
        (
            1,
            "Main data update",
            [sys.executable, str(PROJECT_ROOT / "run_all.py")],
        ),
        (
            2,
            "Sportsbook odds update",
            [sys.executable, str(PROJECT_ROOT / "src" / "odds_api_collector.py")],
        ),
        (
            3,
            "Style Clash AI pipeline",
            [sys.executable, str(PROJECT_ROOT / "src" / "ai_analysis_runner.py")],
        ),
    ]

    for step_number, label, command in steps:
        if not run_step(step_number, label, command):
            return 1

    print(
        "\n[V1 PIPELINE COMPLETE]\n"
        "Updated:\n"
        "- output/octant_data_hub.xlsx\n"
        "- output/sportsbook_odds_hub.xlsx\n"
        "- output/sportsbook_odds_hub_chart.xlsx\n"
        "- output/fight_ai_scores.json\n"
        "- output/style_clash_output_review.md"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
