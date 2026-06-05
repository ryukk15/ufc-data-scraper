"""
Generate OCTANT research angles from pasted markdown notes.

This script is the admin-facing wrapper for Oracle research:
1. Accept markdown notes from a file, stdin, or an interactive paste prompt.
2. Save those notes into output/research-ai-input/latest_research_notes.md.
3. Run the existing Oracle AI generator.
4. Publish the newest JSON to active-research-angles.json for the backend API.

Interactive use:
    python3 run_research_angles_update.py

Then paste the markdown notes and type END on its own line.
"""

from __future__ import annotations

import argparse
import os
from pathlib import Path
import subprocess
import sys


PROJECT_ROOT = Path(__file__).resolve().parent
INPUT_DIR = PROJECT_ROOT / "output" / "research-ai-input"
ACTIVE_INPUT_PATH = INPUT_DIR / "latest_research_notes.md"


def read_interactive_markdown() -> str:
    """Prompt the admin to paste markdown until END is entered."""
    print("\nPaste the full betting notes markdown below.")
    print("When finished, type END on its own line and press Enter.\n")

    lines: list[str] = []
    while True:
        try:
            line = input()
        except EOFError:
            break

        if line.strip() == "END":
            break

        lines.append(line)

    return "\n".join(lines).strip()


def read_markdown(args: argparse.Namespace) -> str:
    """Read markdown from --markdown-file, stdin, or the paste prompt."""
    if args.markdown_file:
        return Path(args.markdown_file).read_text(encoding="utf-8").strip()

    if not sys.stdin.isatty():
        return sys.stdin.read().strip()

    return read_interactive_markdown()


def run_node_step(label: str, script_path: Path, env: dict[str, str]) -> bool:
    """Run one existing Node/Oracle script."""
    print(f"\n[RUN] {label}")
    print(f"      node {script_path.relative_to(PROJECT_ROOT)}")

    result = subprocess.run(
        ["node", str(script_path)],
        cwd=PROJECT_ROOT,
        env=env,
        check=False,
    )

    if result.returncode != 0:
        print(f"\n[ERROR] {label} failed with exit code {result.returncode}.")
        return False

    print(f"[OK] {label} complete.")
    return True


def main() -> int:
    """Run the pasted-note Oracle update flow."""
    parser = argparse.ArgumentParser(description="Generate OCTANT research angles from markdown notes.")
    parser.add_argument("--markdown-file", help="Optional path to a markdown file to use instead of paste input.")
    parser.add_argument("--event", help="Optional event name override, for example 'UFC Fight Night: Song vs. Figueiredo'.")
    args = parser.parse_args()

    print("=" * 72)
    print("OCTANT ORACLE RESEARCH UPDATE")
    print("=" * 72)

    markdown = read_markdown(args)
    if not markdown:
        print("[ERROR] No markdown text was provided.")
        return 1

    INPUT_DIR.mkdir(parents=True, exist_ok=True)
    ACTIVE_INPUT_PATH.write_text(f"{markdown}\n", encoding="utf-8")
    print(f"[OK] Research markdown saved: {ACTIVE_INPUT_PATH.relative_to(PROJECT_ROOT)}")

    env = os.environ.copy()
    env["EVENT_RESEARCH_MD_PATH"] = str(ACTIVE_INPUT_PATH.relative_to(PROJECT_ROOT))
    if args.event:
        env["RESEARCH_EVENT_NAME"] = args.event

    generate_ok = run_node_step(
        "Generate research angles JSON through n8n",
        PROJECT_ROOT / "oracle" / "generate-research-ai-results.js",
        env,
    )
    if not generate_ok:
        print("[STOP] Research JSON was not published because generation failed.")
        return 1

    publish_ok = run_node_step(
        "Publish active research JSON for API",
        PROJECT_ROOT / "oracle" / "publish-research-api-result.js",
        env,
    )
    if not publish_ok:
        return 1

    print("\n[OK] OCTANT Oracle research update complete.")
    print("Updated:")
    print("- output/research-ai-input/latest_research_notes.md")
    print("- output/research-ai-result/active-research-angles.json")
    print("- output/research-ai-result/active-research-angles.md")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
