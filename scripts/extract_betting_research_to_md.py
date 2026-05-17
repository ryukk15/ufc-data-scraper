#!/usr/bin/env python3
"""
Extract DFSBYNUM UFC betting research into clean Markdown/JSON.

Reads local markdown/text notes and image screenshots from:
  src/ufc_betting_data_DFSBYNUM

Images are sent to OpenAI Vision for text extraction. Successfully processed
images are moved to processed_images/ by default, or deleted when
--delete-images is passed.
"""

from __future__ import annotations

import argparse
import base64
import json
import mimetypes
import os
import shutil
import sys
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional

from dotenv import load_dotenv

try:
    from openai import OpenAI
except ImportError:  # pragma: no cover - user-facing dependency guard
    OpenAI = None  # type: ignore[assignment]


SCRIPT_NAME = "extract_betting_research_to_md.py"
PROJECT_ROOT = Path(__file__).resolve().parents[1]
SOURCE_DIR = PROJECT_ROOT / "src" / "ufc_betting_data_DFSBYNUM"
PROCESSED_IMAGES_DIR = SOURCE_DIR / "processed_images"
OUTPUT_MARKDOWN = SOURCE_DIR / "extracted_research.md"
OUTPUT_JSON = SOURCE_DIR / "extracted_research.json"

TEXT_EXTENSIONS = {".md", ".txt"}
IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".webp"}
IGNORED_OUTPUTS = {OUTPUT_MARKDOWN.name, OUTPUT_JSON.name}
DEFAULT_MODEL = os.getenv("OPENAI_VISION_MODEL", "gpt-4o-mini")

VISION_PROMPT = """Extract all UFC betting research from this screenshot.

Focus on:
- fighter names
- fight matchup names
- bet type / prop type
- odds
- unit size
- sportsbook
- confidence/ranking notes if visible
- any short reasoning notes if visible

Preserve betting shorthand but expand it when helpful:
- FDGTD = Fight Does Not Go The Distance
- FGTD = Fight Goes The Distance
- ITD = Inside The Distance
- KO/TKO = Knockout or Technical Knockout
- SUB = Submission
- DEC = Decision

Do not invent picks.
Do not guess unclear text.
If something is unreadable, write [unclear].
Return clean markdown only."""


def log(message: str) -> None:
    print(message, flush=True)


def current_timestamp() -> str:
    return datetime.now().isoformat(timespec="seconds")


def read_text_file(file_path: Path) -> str:
    return file_path.read_text(encoding="utf-8", errors="replace").strip()


def image_to_data_url(file_path: Path) -> str:
    mime_type = mimetypes.guess_type(file_path.name)[0] or "image/png"
    encoded = base64.b64encode(file_path.read_bytes()).decode("utf-8")
    return f"data:{mime_type};base64,{encoded}"


def extract_image_research(client: OpenAI, file_path: Path, model: str) -> str:  # type: ignore[valid-type]
    response = client.responses.create(
        model=model,
        input=[
            {
                "role": "user",
                "content": [
                    {"type": "input_text", "text": VISION_PROMPT},
                    {"type": "input_image", "image_url": image_to_data_url(file_path)},
                ],
            }
        ],
    )

    text = getattr(response, "output_text", "") or ""
    return text.strip()


def unique_archive_path(file_path: Path) -> Path:
    PROCESSED_IMAGES_DIR.mkdir(parents=True, exist_ok=True)
    destination = PROCESSED_IMAGES_DIR / file_path.name

    if not destination.exists():
        return destination

    stem = file_path.stem
    suffix = file_path.suffix
    counter = 2
    while True:
        candidate = PROCESSED_IMAGES_DIR / f"{stem}-{counter}{suffix}"
        if not candidate.exists():
            return candidate
        counter += 1


def archive_or_delete_image(file_path: Path, delete_images: bool) -> Dict[str, str]:
    if delete_images:
        file_path.unlink()
        return {"deleted": "true"}

    destination = unique_archive_path(file_path)
    shutil.move(str(file_path), str(destination))
    return {"archivedTo": str(destination.relative_to(SOURCE_DIR))}


def discover_files() -> Dict[str, List[Path]]:
    text_files: List[Path] = []
    image_files: List[Path] = []

    for file_path in sorted(SOURCE_DIR.iterdir(), key=lambda path: path.name.lower()):
        if file_path.is_dir():
            continue
        if file_path.name in IGNORED_OUTPUTS:
            continue

        suffix = file_path.suffix.lower()
        if suffix in TEXT_EXTENSIONS:
            text_files.append(file_path)
        elif suffix in IMAGE_EXTENSIONS:
            image_files.append(file_path)

    return {"text": text_files, "images": image_files}


def build_markdown(timestamp: str, text_sections: List[Dict[str, str]], image_sections: List[Dict[str, str]]) -> str:
    lines = [
        "# DFSBYNUM UFC Betting Research",
        "",
        f"Generated: {timestamp}",
        "",
        "## Source Markdown Notes",
        "",
    ]

    if text_sections:
        for section in text_sections:
            lines.extend([f"### {section['fileName']}", "", section["content"], ""])
    else:
        lines.extend(["No source markdown or text notes found.", ""])

    lines.extend(["## Extracted Screenshot Research", ""])

    if image_sections:
        for section in image_sections:
            lines.extend([f"### {section['fileName']}", "", section["content"], ""])
    else:
        lines.extend(["No screenshot research extracted.", ""])

    return "\n".join(lines).rstrip() + "\n"


def write_outputs(
    timestamp: str,
    markdown_text: str,
    source_files: List[Dict[str, object]],
) -> None:
    OUTPUT_MARKDOWN.write_text(markdown_text, encoding="utf-8")
    OUTPUT_JSON.write_text(
        json.dumps(
            {
                "source": "DFSBYNUM",
                "createdAt": timestamp,
                "externalResearchText": markdown_text,
                "sourceFiles": source_files,
            },
            indent=2,
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Extract UFC betting research screenshots into Markdown/JSON.")
    parser.add_argument(
        "--delete-images",
        action="store_true",
        help="Delete screenshots after successful extraction instead of moving them to processed_images/.",
    )
    parser.add_argument(
        "--model",
        default=DEFAULT_MODEL,
        help=f"OpenAI vision-capable model to use. Default: {DEFAULT_MODEL}",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    timestamp = current_timestamp()
    dotenv_path = PROJECT_ROOT / ".env"
    load_dotenv(dotenv_path)

    log("=" * 64)
    log("OCTANT DFSBYNUM Betting Research Extractor")
    log("=" * 64)

    if not SOURCE_DIR.exists():
        log(f"[ERROR] Source folder does not exist: {SOURCE_DIR}")
        return 1

    files = discover_files()
    text_files = files["text"]
    image_files = files["images"]
    total_files = len(text_files) + len(image_files)

    log(f"[1] Source folder: {SOURCE_DIR}")
    log(f"[OK] Files found: {total_files} ({len(text_files)} text, {len(image_files)} images)")

    if total_files == 0:
        log("[OK] No files to process. Add .md, .txt, .png, .jpg, .jpeg, or .webp files and run again.")
        return 0

    text_sections: List[Dict[str, str]] = []
    image_sections: List[Dict[str, str]] = []
    source_files: List[Dict[str, object]] = []

    log("")
    log("[2] Processing markdown/text notes...")
    for file_path in text_files:
        try:
            content = read_text_file(file_path)
            text_sections.append({"fileName": file_path.name, "content": content})
            source_files.append({"fileName": file_path.name, "type": "markdown", "status": "processed"})
            log(f"[OK] Text processed: {file_path.name}")
        except Exception as exc:
            source_files.append(
                {"fileName": file_path.name, "type": "markdown", "status": "error", "error": str(exc)}
            )
            log(f"[ERROR] Could not read text file {file_path.name}: {exc}")

    log("")
    log("[3] Processing screenshots with OpenAI Vision...")
    client: Optional[OpenAI] = None  # type: ignore[valid-type]
    if image_files:
        api_key = os.getenv("OPENAI_API_KEY", "").strip()
        if not api_key:
            log("[ERROR] OPENAI_API_KEY is missing from ufc-stat-scraper/.env.")
            log("        Screenshots were not moved or deleted.")
        elif OpenAI is None:
            log("[ERROR] Missing Python package: openai. Install with: pip install openai python-dotenv")
            log("        Screenshots were not moved or deleted.")
        else:
            client = OpenAI(api_key=api_key)

    for file_path in image_files:
        if client is None:
            source_files.append(
                {
                    "fileName": file_path.name,
                    "type": "image",
                    "status": "error",
                    "error": "OpenAI client not available.",
                }
            )
            continue

        try:
            extracted_text = extract_image_research(client, file_path, args.model)
            if not extracted_text:
                raise RuntimeError("OpenAI returned empty extraction text.")

            archive_info = archive_or_delete_image(file_path, args.delete_images)
            image_sections.append({"fileName": file_path.name, "content": extracted_text})
            source_record: Dict[str, object] = {
                "fileName": file_path.name,
                "type": "image",
                "status": "processed",
            }
            source_record.update(archive_info)
            source_files.append(source_record)
            if args.delete_images:
                log(f"[OK] Screenshot processed and deleted: {file_path.name}")
            else:
                log(f"[OK] Screenshot processed: {file_path.name} -> {archive_info.get('archivedTo')}")
        except Exception as exc:
            source_files.append({"fileName": file_path.name, "type": "image", "status": "error", "error": str(exc)})
            log(f"[ERROR] Screenshot extraction failed for {file_path.name}: {exc}")
            log("        File was not moved or deleted.")

    markdown_text = build_markdown(timestamp, text_sections, image_sections)
    write_outputs(timestamp, markdown_text, source_files)

    log("")
    log("[4] Outputs saved")
    log(f"[OK] Markdown: {OUTPUT_MARKDOWN}")
    log(f"[OK] JSON: {OUTPUT_JSON}")
    if image_files and not args.delete_images:
        log(f"[OK] Processed image folder: {PROCESSED_IMAGES_DIR}")

    errors = len([record for record in source_files if record.get("status") == "error"])
    log("")
    log("Summary:")
    log(f"text files processed: {len(text_sections)}")
    log(f"screenshots processed: {len(image_sections)}")
    log(f"errors: {errors}")

    return 0 if errors == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
