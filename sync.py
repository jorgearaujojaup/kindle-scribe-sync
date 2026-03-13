"""
sync.py --- KindleSync main entry point.

Usage:
    py sync.py                  run full sync
    py sync.py --status         print DB status and exit
    py sync.py --uid <UID>      process a single notebook by UID
"""

import argparse
import hashlib
import json
import logging
import sys
from datetime import datetime, timezone
from pathlib import Path

import db
import mtp
import converter
import markdown

LOG_FORMAT = "%(asctime)s  %(levelname)-8s  %(message)s"
LOG_DATE   = "%H:%M:%S"


def _setup_logging(verbose: bool) -> None:
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(format=LOG_FORMAT, datefmt=LOG_DATE, level=level)


def _load_config(path: str = "config.json") -> dict:
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def _hash_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _file_mtime_iso(path: Path) -> str:
    """Return the file modification time as an ISO-8601 UTC string."""
    ts = path.stat().st_mtime
    return datetime.fromtimestamp(ts, tz=timezone.utc).isoformat()


def _file_date(path: Path) -> str:
    """Return the file modification date as YYYY-MM-DD (local time)."""
    ts = path.stat().st_mtime
    return datetime.fromtimestamp(ts).strftime("%Y-%m-%d")


# ---------------------------------------------------------------------------
# Core pipeline — one notebook
# ---------------------------------------------------------------------------

def _process_notebook(config: dict, uid: str, nbk_path: Path, device_mtime: str | None = None) -> str:
    """
    Process a single notebook end-to-end.
    device_mtime: MTP modification time from the device (stored in DB for change detection).
    Returns 'skipped', 'done', or 'error'.
    """
    db_path       = config["sqlite_db_path"]
    file_hash     = _hash_file(nbk_path)
    # Prefer device mtime (used for MTP change detection); fall back to local mtime
    file_mtime    = device_mtime or _file_mtime_iso(nbk_path)
    notebook_date = _file_date(nbk_path)

    db.upsert_copied(db_path, uid, file_hash, file_mtime)

    if not db.needs_conversion(db_path, uid, file_hash):
        logging.debug("%-45s  skipped (unchanged)", uid)
        return "skipped"

    day_index = db.next_index_for_date(db_path, notebook_date)

    db.set_processing(db_path, uid)
    try:
        result    = converter.convert(config, uid, nbk_path)
        note_path = markdown.write_note(
            config, uid, notebook_date, day_index, result.page_count, result.ocr_texts
        )
        title = markdown._note_title(notebook_date, day_index)
        db.set_done(
            db_path, uid, title, notebook_date, day_index,
            result.page_count, str(note_path),
        )
        logging.info("%-45s  done  (%d pages)  %r", uid, result.page_count, title)
        return "done"

    except Exception as exc:
        msg = str(exc)
        db.set_error(db_path, uid, msg)
        logging.error("%-45s  error: %s", uid, msg)
        return "error"


# ---------------------------------------------------------------------------
# Commands
# ---------------------------------------------------------------------------

def cmd_sync(config: dict, single_uid: str | None, local: bool = False) -> None:
    db.init(config["sqlite_db_path"])

    if single_uid:
        # Process one notebook that is already in source/
        nbk_path = Path(config["local_source_path"]) / single_uid / "nbk"
        if not nbk_path.exists():
            logging.error("nbk file not found locally: %s", nbk_path)
            logging.error("Run without --uid to copy from device first.")
            sys.exit(1)
        _process_notebook(config, single_uid, nbk_path)
        return

    if local:
        # Reprocess all notebooks already in source/ without touching the device
        source_dir = Path(config["local_source_path"])
        nbk_files  = sorted(source_dir.glob("*/nbk"))
        if not nbk_files:
            logging.warning("No nbk files found in %s", source_dir)
            return
        logging.info("Local reprocess: %d notebook(s) in source/ …", len(nbk_files))
        counts = {"done": 0, "skipped": 0, "error": 0}
        for nbk_path in nbk_files:
            uid     = nbk_path.parent.name
            outcome = _process_notebook(config, uid, nbk_path)
            counts[outcome] += 1
        logging.info(
            "Reprocess complete — done: %d  skipped: %d  error: %d",
            counts["done"], counts["skipped"], counts["error"],
        )
        return

    # Full sync
    logging.info("Copying notebooks from device …")
    copied = mtp.copy_all(config)

    if not copied:
        logging.warning("No notebooks copied — is the Kindle connected?")
        return

    counts = {"done": 0, "skipped": 0, "error": 0}
    for uid, nbk_path, device_mtime in copied:
        outcome = _process_notebook(config, uid, nbk_path, device_mtime)
        counts[outcome] += 1

    parts = [f"converted: {counts['done']}"]
    if counts["error"]:
        parts.append(f"error: {counts['error']}")
    if counts["skipped"]:
        parts.append(f"unchanged: {counts['skipped']}")
    logging.info("Sync complete — %s", "  ".join(parts))


def cmd_status(config: dict) -> None:
    db.init(config["sqlite_db_path"])
    records = db.all_records(config["sqlite_db_path"])
    if not records:
        print("No records in database.")
        return

    fmt = "{:<45}  {:<12}  {:<6}  {}"
    print(fmt.format("UID", "STATUS", "PAGES", "TITLE"))
    print("-" * 90)
    for r in records:
        print(fmt.format(
            r["notebook_uid"][:45],
            r["conversion_status"],
            r["page_count"] or "-",
            r["title"] or r["error_message"] or "",
        ))
    print()
    from collections import Counter
    counts = Counter(r["conversion_status"] for r in records)
    print("Total:", len(records), " | ", "  ".join(f"{k}: {v}" for k, v in counts.items()))


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main() -> None:
    parser = argparse.ArgumentParser(description="KindleSync — sync Kindle Scribe notebooks to Obsidian")
    parser.add_argument("--config",   default="config.json", help="Path to config.json")
    parser.add_argument("--status",   action="store_true",   help="Print DB status and exit")
    parser.add_argument("--uid",      metavar="UID",         help="Process a single notebook UID")
    parser.add_argument("--local",    action="store_true",   help="Reprocess source/ without copying from device")
    parser.add_argument("--verbose",  action="store_true",   help="Enable debug logging")
    args = parser.parse_args()

    _setup_logging(args.verbose)
    config = _load_config(args.config)

    if args.status:
        cmd_status(config)
    else:
        cmd_sync(config, args.uid, local=args.local)


if __name__ == "__main__":
    main()
