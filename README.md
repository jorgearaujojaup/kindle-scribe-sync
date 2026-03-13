# KindleSync

Automatically sync Kindle Scribe handwritten notebooks to an Obsidian vault as Markdown notes with embedded SVG page images and searchable OCR text.

## What it does

When you connect your Kindle Scribe via USB and run KindleSync, it:

1. Detects the device via MTP (no drive letter needed)
2. Copies only new or changed notebooks from the device
3. Converts each notebook to SVG pages using Calibre
4. Runs OCR on the pages using Tesseract (optional)
5. Generates a Markdown note per notebook, organised by date, with the SVG pages embedded and OCR text included as searchable comments

The result in Obsidian looks like this:

```
Kindle/
  notes/
    2026/
      03/
        12/
          Notebook_2026_03_12_01.md
          Notebook_2026_03_12_02.md
  images/
    715e98e7-...-p001.svg
    715e98e7-...-p002.svg
```

Each note contains the handwritten pages as embedded SVGs (rendered natively by Obsidian) and the OCR text hidden in comment blocks, making your handwriting searchable.

## Requirements

### Software

| Software | Purpose | Download |
|---|---|---|
| Python 3.x | Runtime | https://www.python.org/downloads/windows/ |
| Calibre | Converts nbk → EPUB | https://calibre-ebook.com/download_windows |
| KFX Input plugin | Handles Amazon's proprietary format | Calibre → Preferences → Plugins → search "KFX Input" |
| Tesseract OCR | Text extraction (optional) | https://github.com/UB-Mannheim/tesseract/wiki |
| Inkscape | SVG rasterisation for OCR (optional) | https://inkscape.org/release/ |

### Python dependencies

```bat
pip install pywin32
```

## Setup

1. **Clone the repository** into a local folder, e.g. `X:\Obsidian\kindlesync\`

2. **Install dependencies** listed above

3. **Edit `config.json`** to match your paths:

```json
{
  "mtp_device_name": "Kindle Scribe",
  "mtp_notebooks_path": "Internal Storage/.notebooks",
  "local_source_path": "X:\\Obsidian\\kindlesync\\source",
  "work_path": "X:\\Obsidian\\kindlesync\\work",
  "obsidian_notes_path": "X:\\Obsidian\\JA\\Kindle\\notes",
  "obsidian_images_path": "X:\\Obsidian\\JA\\Kindle\\images",
  "sqlite_db_path": "X:\\Obsidian\\kindlesync\\db\\kindle_sync.db",
  "calibre_convert": "C:\\Program Files\\Calibre2\\ebook-convert.exe",
  "tesseract_cmd": "C:\\Program Files\\Tesseract-OCR\\tesseract.exe",
  "tesseract_lang": "por+eng",
  "ocr_width": 1560,
  "inkscape_cmd": "C:\\Program Files\\Inkscape\\bin\\inkscape.exe",
  "imagemagick_cmd": "magick"
}
```

OCR is optional — if `tesseract_cmd` or `inkscape_cmd` are missing or not installed, pages are still converted and embedded; OCR is silently skipped.

## Usage

Connect your Kindle Scribe via USB, then double-click `kindlesync.bat` or run from the terminal:

```bat
REM Full sync (copies from device and processes changed notebooks)
kindlesync.bat

REM Reprocess notebooks already in source\ without connecting the device
kindlesync.bat --local

REM Process a single notebook by UID
kindlesync.bat --uid 715e98e7-5a90-cb97-d5df-4665157a8bc2

REM Show status of all notebooks in the database
kindlesync.bat --status

REM Verbose/debug output
kindlesync.bat --verbose
```

On a typical run after the initial sync, only new or updated notebooks are processed. Unchanged notebooks produce no output.

## How change detection works

KindleSync tracks each notebook in a SQLite database (`db/kindle_sync.db`). Before copying a file from the device, it reads the MTP modification time (`item.ModifyDate`) and compares it with the stored device mtime. If they match and the notebook was previously converted successfully, the copy and conversion are both skipped.

After copying, a SHA-256 hash of the local file provides a second layer of verification before triggering Calibre conversion.

## Note format

```markdown
# Notebook_2026_03_12_01

## Page 1
![[Kindle/images/715e98e7-...-p001.svg]]

%% OCR
text extracted from page 1
%%

## Page 2
![[Kindle/images/715e98e7-...-p002.svg]]
```

The `%% … %%` blocks are Obsidian comments — not visible in reading mode but fully indexed for search.

## Technical notes

- **MTP access**: uses the Windows Shell namespace via `pywin32` (`win32com.client`). The Kindle does not mount as a drive letter.
- **Notebook format**: Kindle Scribe `nbk` files are Amazon's proprietary KDF format (KFX variant stored in a fingerprinted SQLite database). Standard SQLite tools cannot open them. Calibre's KFX Input plugin handles the conversion.
- **SVG size**: Calibre produces SVGs with a `viewBox` of `0 0 15624 20832`. Obsidian renders these natively at any size. For OCR, Inkscape exports at `--export-width=1560` (≈150 DPI at actual screen dimensions) rather than using DPI-based scaling, which would produce a 24 000 × 32 000 px image.
- **Folder structure**: The Kindle Scribe's notebook folder organisation is stored in the Android system partition and is not accessible via MTP. Notes are organised by date only.

## File structure

```
kindlesync/
  sync.py          # main entry point
  mtp.py           # MTP device access and file transfer
  converter.py     # Calibre conversion, SVG extraction, OCR pipeline
  markdown.py      # Markdown note generation
  db.py            # SQLite tracking database
  config.json      # runtime configuration
  kindlesync.bat   # launcher
  source/          # nbk files copied from device
  work/            # temporary conversion files
  db/
    kindle_sync.db
  specs/
    kindle_obsidian_spec.md
```

## License

MIT
