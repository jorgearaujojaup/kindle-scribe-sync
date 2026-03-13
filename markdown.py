"""
markdown.py --- Generate and write the Obsidian Markdown note for a notebook.

Provides:
  - write_note(config, uid, notebook_date, day_index, page_count, ocr_texts) -> Path
"""

import logging
import os
from pathlib import Path

logger = logging.getLogger(__name__)

# Obsidian embed path relative to vault root (must match images folder location)
_IMAGE_VAULT_PATH = "Kindle/images"


def _note_title(notebook_date: str, day_index: int) -> str:
    """Build the canonical notebook title: Notebook_YYYY_MM_DD_NN."""
    date_part = notebook_date.replace("-", "_")
    return f"Notebook_{date_part}_{day_index:02d}"


def _build_markdown(title: str, uid: str, page_count: int, ocr_texts: list[str]) -> str:
    lines = [f"# {title}", ""]
    for page in range(1, page_count + 1):
        image = f"{_IMAGE_VAULT_PATH}/{uid}-p{page:03d}.svg"
        lines += [f"## Page {page}", f"![[{image}]]"]
        idx = page - 1
        if idx < len(ocr_texts) and ocr_texts[idx]:
            lines += ["", "%% OCR", ocr_texts[idx], "%%"]
        lines.append("")
    return "\n".join(lines)


def write_note(
    config: dict,
    uid: str,
    notebook_date: str,
    day_index: int,
    page_count: int,
    ocr_texts: list[str],
) -> Path:
    """
    Write the Markdown note to the Obsidian notes folder under year/month/day/.
    Uses an atomic write (temp file → rename) to avoid partial files.
    Returns the path of the written note.
    """
    year, month, day = notebook_date.split("-")
    notes_dir = Path(config["obsidian_notes_path"]) / year / month / day
    notes_dir.mkdir(parents=True, exist_ok=True)

    title     = _note_title(notebook_date, day_index)
    note_path = notes_dir / f"{title}.md"
    tmp_path  = note_path.with_suffix(".tmp")

    content = _build_markdown(title, uid, page_count, ocr_texts)

    tmp_path.write_text(content, encoding="utf-8")
    os.replace(tmp_path, note_path)   # atomic on Windows (same drive)

    logger.info("Note written: %s (%d pages)", note_path.name, page_count)
    return note_path
