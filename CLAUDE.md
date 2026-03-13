# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

**KindleSync** is a local Windows pipeline that syncs Kindle Scribe notebooks (connected via USB) into an Obsidian vault as Markdown notes with embedded SVG page images.

The full specification is at `specs/kindle_obsidian_spec.md`.

## Pipeline Steps

1. Detect Kindle Scribe via Windows Shell namespace (MTP — no drive letter)
2. Transfer each `nbk` file from `This PC\Kindle Scribe\Internal Storage\.notebooks\{GUID}\nbk` → `X:\Obsidian\kindlesync\source\`
3. Hash each `nbk` file and check SQLite DB — skip if unchanged
4. Rename `nbk` → `{GUID}.kfx` and run Calibre conversion:
   ```
   ebook-convert {GUID}.kfx {GUID}.epub
   ```
5. Extract SVG pages and title from EPUB (`content.opf` → spine order → `OEBPS/*.svg`)
6. Copy SVGs to `X:\Obsidian\JA\Kindle\images\{GUID}-p001.svg` etc.
7. Generate Markdown note → `X:\Obsidian\JA\Kindle\notes\`
8. Update SQLite record with status `done`

## Key Technical Findings (from spike)

- **MTP access**: use `win32com` Shell namespace (`Shell.Application` → `NameSpace(THIS_PC_GUID)`) — the `wpd` PyPI package is unrelated (it's a PDF tool)
- **Notebook format**: `nbk` files are KDF (Amazon's KFX variant) stored as SQLite with a fingerprinted (nulled) schema — standard SQLite tools cannot open them
- **Conversion**: Calibre's KFX Input plugin (v2.29+) removes the fingerprint and converts to EPUB with one SVG per page
- **Title**: extracted from `<dc:title>` in `content.opf` inside the EPUB — format is `Notebook {book_id} {date}`
- **Image format**: SVG (vector strokes, scales perfectly) — no PNG conversion needed; Obsidian renders `![[image.svg]]` natively
- **`wpd` PyPI package**: DO NOT USE — it is a web-to-PDF tool, not a Windows Portable Devices library

## Folder Layout

```
X:\Obsidian\kindlesync\
    source\       # nbk files copied from Kindle (one per notebook GUID)
    work\         # intermediate .kfx and .epub files during conversion
    output\
    db\
        kindle_sync.db

X:\Obsidian\JA\Kindle\
    notes\        # generated .md files
    images\       # <notebook_guid>-p001.svg, <notebook_guid>-p002.svg, etc.
```

## Configuration

```json
{
  "mtp_device_name": "Kindle Scribe",
  "mtp_notebooks_path": "Internal Storage/.notebooks",
  "local_source_path": "X:\\Obsidian\\kindlesync\\source",
  "work_path": "X:\\Obsidian\\kindlesync\\work",
  "obsidian_notes_path": "X:\\Obsidian\\JA\\Kindle\\notes",
  "obsidian_images_path": "X:\\Obsidian\\JA\\Kindle\\images",
  "sqlite_db_path": "X:\\Obsidian\\kindlesync\\db\\kindle_sync.db",
  "calibre_convert": "C:\\Program Files\\Calibre2\\ebook-convert.exe"
}
```

## SQLite Schema

```sql
CREATE TABLE IF NOT EXISTS notebooks (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    notebook_uid TEXT NOT NULL UNIQUE,
    file_hash TEXT NOT NULL,
    last_copied_at TEXT,
    last_converted_at TEXT,
    conversion_status TEXT NOT NULL DEFAULT 'pending',
    page_count INTEGER,
    title TEXT,
    markdown_path TEXT,
    error_message TEXT
);
```

## Markdown Output Format

```markdown
# <Notebook Title>

## Page 1
![[Kindle/images/<notebook_guid>-p001.svg]]

## Page 2
![[Kindle/images/<notebook_guid>-p002.svg]]
```

## Key Requirements

- Errors must be logged per notebook without stopping the overall process
- Only reconvert when the `nbk` file hash changes
- SVG naming: `<notebook_guid>-p001.svg`, `<notebook_guid>-p002.svg`, etc.
- MTP device name to match: `"Kindle Scribe"` (case-insensitive substring match)

## External Dependencies

### Software (manual install)

| Software | Download |
|---|---|
| Python 3.x | https://www.python.org/downloads/windows/ |
| Calibre | https://calibre-ebook.com/download_windows |
| KFX Input plugin | Install from Calibre → Preferences → Plugins → Get new plugins → search "KFX Input" |

### Python libraries

| Library | Purpose | Link |
|---|---|---|
| `pywin32` | MTP access via Windows Shell namespace (`win32com`) | https://pypi.org/project/pywin32/ |

Install with:

```bat
pip install pywin32
```
