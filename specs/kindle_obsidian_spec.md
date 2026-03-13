# Specification --- Kindle Scribe → SVG/Markdown → Obsidian Pipeline

## 1. Objective

Implement a local Windows process that synchronizes notebooks from a
Kindle Scribe connected via USB to a local folder and generates Markdown
notes in an Obsidian vault, with incremental change tracking through a
SQLite database.

The system must:

1.  detect the Kindle Scribe as a connected MTP device via the Windows
    Shell namespace (no drive letter required);
2.  transfer only new or changed notebooks from device to local storage,
    using MTP device mtime for change detection;
3.  check, for each notebook, whether it has already been converted;
4.  if new or changed:
    1.  convert the `nbk` file to EPUB using Calibre and the KFX Input plugin;
    2.  extract SVG page images from the EPUB;
    3.  copy SVGs to the Obsidian vault;
    4.  optionally rasterise each SVG and run Tesseract OCR;
    5.  generate a Markdown note in the Obsidian vault under a
        `year/month/day` subfolder;
5.  allow Obsidian to automatically detect the generated files.

------------------------------------------------------------------------

## 2. Technical background

### 2.1 Notebook file format

Kindle Scribe notebooks are stored on the device at:

    Internal Storage/.notebooks/{GUID}/nbk

Each `nbk` file is a **KDF (Kindle Data Format)** file — Amazon's
proprietary variant of the KFX format — stored inside an SQLite
database. The SQLite schema table is intentionally fingerprinted
(nulled) by Amazon, which causes all standard SQLite tools to fail with
"malformed database schema". The content is encoded in **Amazon Ion**
binary format using a proprietary stroke schema called NMDL.

**Standard SQLite tools cannot open `nbk` files.** The only known
open-source tool that handles the fingerprint and can convert these
files is the **KFX Input plugin for Calibre** (v2.2.0+).

Each notebook folder also contains `nbk-journal` (SQLite WAL file) and
`actions.log` (sync status log). Neither contains human-readable
metadata such as title or folder path.

### 2.2 MTP access

The Kindle Scribe connects to Windows via **MTP (Media Transfer
Protocol)**. It does not mount as a drive letter. Access is done
through the **Windows Shell namespace** using `win32com`:

```python
shell   = win32com.client.Dispatch("Shell.Application")
this_pc = shell.NameSpace("::{20D04FE0-3AEA-1069-A2D8-08002B30309D}")
```

The device appears as `"Kindle Scribe"` under This PC. Navigation into
the device uses `Shell.NameSpace(item.Path)` or `item.GetFolder` for
MTP paths. File transfer uses `folder.CopyHere(item, 4 | 16)`.
Change detection uses `item.ModifyDate` (MTP device mtime).

> **Note:** The `wpd` package on PyPI is a completely unrelated web-to-PDF
> tool. Do not use it. MTP access must be done via `pywin32`.

### 2.3 Notebook folder structure on device

The `.notebooks` directory is **flat** — all notebooks share the same
level regardless of how the user organises them in the Kindle UI. The
Kindle's folder/collection structure is stored in the Android system
partition, which is not accessible via MTP.

Only UUID-named folders are valid notebooks:

    Internal Storage/.notebooks/
        {GUID}/           ← valid notebook (UUID pattern)
            nbk
            nbk-journal
            actions.log
        {ASIN}!!EBOK!!notebook/   ← book annotation, excluded
        thumbnails/               ← excluded
        clipboard/                ← excluded
        page_cache/               ← excluded
        .tmp/                     ← excluded

The sync index database is at `Internal Storage/.sync/KSDKNoteSyncDB.sqlite`
but contains only Ion binary blobs with no readable title or folder metadata.

### 2.4 Conversion output

Calibre converts each `nbk` (renamed to `.kfx`) to an **EPUB** file
containing:

- `content.opf` — metadata including `<dc:title>` (notebook title)
- `OEBPS/*.svg` — one SVG file per notebook page (vector strokes)
- `OEBPS/*.xhtml` — one XHTML wrapper per page (spine order)

The page order is determined by the `<spine>` element in `content.opf`.
SVG files use a `viewBox` of `0 0 15624 20832` (Kindle Scribe canvas).

Obsidian renders SVG files natively via `![[image.svg]]`. No rasterisation
to PNG is required for display — only for OCR.

### 2.5 OCR pipeline

SVG pages cannot be passed directly to Tesseract. The pipeline is:

1.  **Rasterise**: run Inkscape in batch mode (one process per notebook)
    using `--export-width=1560` (≈150 DPI at actual screen size);
    Inkscape writes `{name}.png` alongside each SVG, which are then
    moved to `work\`;
2.  **OCR**: run Tesseract on each PNG; delete PNG after text extraction;
3.  **Embed**: insert OCR text into the Markdown note as Obsidian
    comment blocks (`%% OCR … %%`) — invisible in reading view but
    indexed for search.

> **Important:** `--export-dpi` must NOT be used for Kindle SVGs.
> The `viewBox` is 15624×20832 SVG units; at 96 SVG-units/inch,
> this makes the document ~163 inches wide, so DPI-based sizing
> produces an enormous (24 000×32 000 px) image that Tesseract cannot
> handle. Use `--export-width` instead.

------------------------------------------------------------------------

## 3. Folder structure

### Local working directory

    X:\Obsidian\kindlesync\
        source\           # nbk files copied from device (one per notebook GUID)
        work\             # intermediate .kfx, .epub, and _ocr.png files
        db\
            kindle_sync.db

### Obsidian vault

    X:\Obsidian\JA\Kindle\
        notes\
            {YYYY}\
                {MM}\
                    {DD}\
                        Notebook_YYYY_MM_DD_NN.md
        images\           # SVG pages: <notebook_guid>-p001.svg, etc.

------------------------------------------------------------------------

## 4. Functional requirements

### RF-00 --- MTP access to the Kindle Scribe

The system must access the Kindle Scribe via the Windows Shell namespace
without relying on a drive letter.

Criteria:

-   locate the device by name (`"Kindle Scribe"`, case-insensitive) under
    This PC in the Shell namespace;
-   navigate to `Internal Storage/.notebooks`;
-   list notebook folders (UUIDs) inside `.notebooks`;
-   transfer the `nbk` file from each notebook folder to the local
    `source\` directory using `Shell.CopyHere`;
-   only copy notebooks that are new or changed (detected via MTP
    device mtime stored in DB).

Library: `pywin32` — https://pypi.org/project/pywin32/

------------------------------------------------------------------------

### RF-01 --- Copy notebooks from the Kindle

For each notebook folder found under `.notebooks` on the device:

-   only include folders whose name matches a UUID pattern — skip
    `!!EBOK!!notebook`, `thumbnails`, `clipboard`, `page_cache`, `.tmp`,
    and any other non-notebook folders;
-   read the `nbk` item's MTP mtime (`item.ModifyDate`);
-   if DB has `conversion_status = 'done'` and stored `file_mtime`
    matches the MTP mtime (at second precision) → skip copy silently;
-   otherwise transfer `nbk` to `source\{GUID}\nbk`;
-   log each copy (`↓`) or error; unchanged notebooks are logged at
    DEBUG only;
-   log a single summary line: "Skipped N unchanged notebook(s).".

------------------------------------------------------------------------

### RF-02 --- Incremental detection via SQLite

Before converting, check whether the notebook needs (re)conversion.

Criteria:

-   compute SHA-256 hash of the local `nbk` file;
-   upsert the record into `kindle_sync.db` (updates hash, device mtime,
    and resets status to `pending` if the hash changed);
-   skip conversion only when `conversion_status = 'done'` AND hash is
    unchanged;
-   reconvert when status is `pending`, `processing` (interrupted run),
    or `error`;
-   skipped notebooks produce no console output (logged at DEBUG).

------------------------------------------------------------------------

### RF-03 --- Conversion to EPUB via Calibre

Convert each new or changed `nbk` file to EPUB using Calibre.

Steps:

1.  copy `source\{GUID}\nbk` → `work\{GUID}.kfx`
    (Calibre requires a file extension to detect the format);
2.  run:
    ```
    ebook-convert work\{GUID}.kfx work\{GUID}.epub
    ```
3.  Calibre's KFX Input plugin removes the fingerprint and converts
    the Ion/NMDL stroke data to SVG pages.

Criteria:

-   one EPUB produced per notebook;
-   conversion exits with code 0 on success;
-   on failure, log stderr and mark the notebook as `error` in the DB.

------------------------------------------------------------------------

### RF-04 --- SVG extraction

Extract page images from the EPUB.

Steps:

1.  open the EPUB as a ZIP archive;
2.  parse `content.opf` to extract:
    -   `<spine>` item order → page sequence;
3.  for each spine item that has a matching `.svg` in `OEBPS/`:
    -   copy the SVG to `X:\Obsidian\JA\Kindle\images\{GUID}-p{NNN}.svg`
        (zero-padded 3-digit page number);
4.  record the page count.

Criteria:

-   pages extracted in spine order;
-   SVG filenames follow the `{GUID}-p{NNN}.svg` convention.

------------------------------------------------------------------------

### RF-05 --- OCR (optional)

Rasterise each SVG page and extract text using Tesseract.

Steps:

1.  run Inkscape in batch mode for all pages of one notebook (single
    process invocation): `inkscape --export-width=<px> --export-type=png *.svg`;
2.  move the produced PNGs from `images\` to `work\`;
3.  for each PNG, run Tesseract with the configured language(s);
4.  delete the PNG after text extraction;
5.  collect one text string per page (empty string if OCR skipped or failed).

Criteria:

-   OCR is silently skipped if `tesseract_cmd` is not configured or not
    found, or if no rasteriser is available;
-   a single Inkscape process handles all pages of one notebook;
-   temporary PNGs are always deleted.

------------------------------------------------------------------------

### RF-06 --- Markdown generation

Each notebook produces one Markdown file in the Obsidian vault.

Note title: `Notebook_YYYY_MM_DD_NN`
- `YYYY_MM_DD` — local date from the `nbk` file's modification time;
- `NN` — 1-based daily index (increments per day across all notebooks).

Output path: `{obsidian_notes_path}/{YYYY}/{MM}/{DD}/Notebook_YYYY_MM_DD_NN.md`

Structure:

```markdown
# Notebook_YYYY_MM_DD_NN

## Page 1
![[Kindle/images/<notebook_guid>-p001.svg]]

%% OCR
<extracted text for page 1>
%%

## Page 2
![[Kindle/images/<notebook_guid>-p002.svg]]
```

The `%% … %%` OCR block is only included when OCR text is non-empty.
It is treated as a comment by Obsidian (invisible in reading view) but
is indexed for full-text search.

Criteria:

-   one heading per page with the Obsidian embed link;
-   file written atomically (write to `.tmp`, then `os.replace()`);
-   overwrites any previous version of the same note.

------------------------------------------------------------------------

### RF-07 --- Finalisation

After successful conversion and Markdown generation:

1.  update the SQLite record: set `conversion_status = 'done'`,
    `last_converted_at`, `page_count`, `title`, `notebook_date`,
    `day_index`, `markdown_path`;
2.  delete the intermediate `.kfx` and `.epub` files from `work\`
    (cleanup happens in a `finally` block — always runs).

On any unhandled exception during conversion:

1.  set `conversion_status = 'error'` and store `error_message`;
2.  intermediate files are still deleted by the `finally` block;
3.  continue to the next notebook.

------------------------------------------------------------------------

## 5. SQLite data model

```sql
CREATE TABLE IF NOT EXISTS notebooks (
    id                  INTEGER PRIMARY KEY AUTOINCREMENT,
    notebook_uid        TEXT NOT NULL UNIQUE,  -- folder GUID on device
    file_hash           TEXT NOT NULL,         -- SHA-256 of local nbk
    file_mtime          TEXT,                  -- MTP device mtime (ISO UTC)
    notebook_date       TEXT,                  -- YYYY-MM-DD from nbk mtime
    day_index           INTEGER,               -- 1-based daily index
    title               TEXT,                  -- Notebook_YYYY_MM_DD_NN
    last_copied_at      TEXT,
    last_converted_at   TEXT,
    conversion_status   TEXT NOT NULL DEFAULT 'pending',
    page_count          INTEGER,
    markdown_path       TEXT,
    error_message       TEXT
);
```

`conversion_status` values: `pending`, `processing`, `done`, `error`.

Columns `file_mtime`, `notebook_date`, and `day_index` were added via
`ALTER TABLE` migrations for backwards compatibility with existing databases.

------------------------------------------------------------------------

## 6. Detailed process

### Step 1 --- MTP transfer

1.  dispatch `Shell.Application` via `win32com`;
2.  open `This PC` namespace (GUID `{20D04FE0-3AEA-1069-A2D8-08002B30309D}`);
3.  find the item whose name contains `"Kindle Scribe"`;
4.  navigate: `Internal Storage` → `.notebooks`;
5.  filter subfolders to only UUID-pattern names;
6.  for each valid notebook folder:
    a.  find the `nbk` child item and read its `ModifyDate`;
    b.  check DB: if `status = 'done'` and device mtime matches stored
        `file_mtime` → skip (log at DEBUG);
    c.  otherwise: delete any stale local copy, call
        `CopyHere(nbk_item, 4 | 16)` into `source\{GUID}\`;
    d.  poll until the file appears locally (timeout: 60 s);
7.  log a summary of how many notebooks were skipped.

### Step 2 --- Hash and validate

For each notebook returned by Step 1:

1.  compute SHA-256 hash of the local `nbk` file;
2.  call `upsert_copied` → inserts new record or updates hash/mtime/status;
3.  call `needs_conversion` → returns False only if `status = 'done'`
    and hash is unchanged; otherwise proceed to conversion.

### Step 3 --- Calibre conversion

1.  copy `nbk` → `work\{GUID}.kfx`;
2.  run `ebook-convert work\{GUID}.kfx work\{GUID}.epub` via subprocess;
3.  capture stdout/stderr; raise on non-zero exit code.

### Step 4 --- SVG extraction

1.  open `work\{GUID}.epub` with `zipfile.ZipFile`;
2.  parse `content.opf`;
3.  extract spine-ordered SVGs;
4.  write SVGs to `images\`;
5.  record page count.

### Step 5 --- OCR

1.  if Tesseract and Inkscape are configured:
    a.  run Inkscape batch: `inkscape --export-width=1560 --export-type=png *.svg`;
    b.  for each PNG: run Tesseract, collect text, delete PNG;
2.  otherwise return empty strings for all pages.

### Step 6 --- Markdown

1.  determine `notebook_date` (YYYY-MM-DD from nbk mtime) and `day_index`
    (next available index for that date from DB);
2.  build title: `Notebook_YYYY_MM_DD_NN`;
3.  write note to `{notes_path}/{YYYY}/{MM}/{DD}/Notebook_YYYY_MM_DD_NN.md`
    with SVG embeds and OCR blocks.

### Step 7 --- Finalise

1.  update DB record with all metadata;
2.  delete `work\{GUID}.kfx` and `work\{GUID}.epub`.

------------------------------------------------------------------------

## 7. Code structure

All source files live in `X:\Obsidian\kindlesync\`.

| File | Responsibility |
|---|---|
| `sync.py` | Main entry point; orchestrates the full pipeline |
| `mtp.py` | MTP device access, change detection, and `nbk` file transfer |
| `converter.py` | Calibre conversion, SVG extraction, and OCR pipeline |
| `markdown.py` | Markdown note generation and atomic file write |
| `db.py` | SQLite initialisation, hash checks, and status updates |
| `config.json` | Runtime configuration (paths, device name, OCR settings) |
| `kindlesync.bat` | Double-click launcher for manual runs |

### Usage

```bat
REM Full sync (requires Kindle connected)
kindlesync.bat

REM Print DB status
kindlesync.bat --status

REM Process a single notebook already in source\
kindlesync.bat --uid 715e98e7-5a90-cb97-d5df-4665157a8bc2

REM Reprocess all notebooks in source\ without copying from device
kindlesync.bat --local

REM Verbose output
kindlesync.bat --verbose
```

------------------------------------------------------------------------

## 8. Configuration

File: `X:\Obsidian\kindlesync\config.json`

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
  "ocr_dpi": 150,
  "ocr_width": 1560,
  "inkscape_cmd": "C:\\Program Files\\Inkscape\\bin\\inkscape.exe",
  "imagemagick_cmd": "magick"
}
```

| Key | Description |
|---|---|
| `mtp_device_name` | Device name substring to match under This PC |
| `local_source_path` | Where `nbk` files are stored locally |
| `work_path` | Temporary directory for `.kfx`, `.epub`, and OCR PNGs |
| `obsidian_notes_path` | Root of the notes folder in the Obsidian vault |
| `obsidian_images_path` | Where SVG page images are stored |
| `sqlite_db_path` | Path to the tracking database |
| `calibre_convert` | Full path to `ebook-convert.exe` |
| `tesseract_cmd` | Full path to `tesseract.exe` (OCR optional) |
| `tesseract_lang` | Tesseract language codes (e.g. `por+eng`) |
| `ocr_width` | PNG export width in pixels for Inkscape (default: 1560) |
| `inkscape_cmd` | Full path to `inkscape.exe` (rasteriser) |
| `imagemagick_cmd` | ImageMagick command (fallback rasteriser) |

------------------------------------------------------------------------

## 9. Acceptance criteria

-   Kindle Scribe is detected via MTP without requiring a drive letter;
-   only new or changed notebooks are copied from the device;
-   already-converted, unchanged notebooks produce no console output;
-   new or changed notebooks produce SVG images + Markdown note;
-   notes are organised under `{year}/{month}/{day}/` subfolders;
-   note titles follow the `Notebook_YYYY_MM_DD_NN` format;
-   OCR text is embedded in notes as Obsidian comment blocks;
-   OCR is gracefully skipped if Inkscape or Tesseract is not available;
-   notes appear automatically in Obsidian;
-   a conversion error on one notebook does not stop the others;
-   intermediate files are cleaned up after each notebook.

------------------------------------------------------------------------

## 10. Dependencies

### 10.1 Software (manual install)

| Software | Purpose | Download |
|---|---|---|
| Python 3.x | Runtime | https://www.python.org/downloads/windows/ |
| Calibre | EPUB conversion engine | https://calibre-ebook.com/download_windows |
| KFX Input plugin | Converts Amazon KFX/KDF (nbk) format; install from Calibre → Preferences → Plugins → Get new plugins → search "KFX Input" | https://www.mobileread.com/forums/showthread.php?t=291290 |
| Tesseract OCR | Text extraction from rasterised pages | https://github.com/UB-Mannheim/tesseract/wiki |
| Inkscape | SVG rasterisation for OCR | https://inkscape.org/release/ |

### 10.2 Python libraries

| Library | Purpose | Link |
|---|---|---|
| `pywin32` | Windows Shell namespace access for MTP transfer | https://pypi.org/project/pywin32/ |

### 10.3 Installation

```bat
pip install pywin32
```

`requirements.txt`:

```text
pywin32
```

------------------------------------------------------------------------

## 11. Known limitations

-   **Folder structure**: the Kindle Scribe's notebook folder/collection
    organisation is stored in the Android system partition, which is not
    accessible via MTP. Notes are therefore organised by date only.
-   **OCR quality**: Tesseract is trained on printed fonts. Handwritten
    notes will produce imperfect results, but partial recognition is
    still useful for keyword search in Obsidian.
-   **MTP file sizes**: the Windows Shell namespace reports MTP file
    sizes as 0 bytes. Sizes are not used for change detection; device
    mtime (`item.ModifyDate`) is used instead.

------------------------------------------------------------------------

## 12. Future extensions

-   automatic sync triggered by Kindle USB connection event;
-   graphical interface or system tray icon;
-   semantic indexing of notes via embeddings.
