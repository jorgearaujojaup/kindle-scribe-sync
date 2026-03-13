"""
db.py --- SQLite tracking database for KindleSync.

Provides:
  - init(db_path)
  - needs_conversion(db_path, uid, file_hash) -> bool
  - upsert_copied(db_path, uid, file_hash, file_mtime)
  - next_index_for_date(db_path, date_str) -> int
  - set_processing(db_path, uid)
  - set_done(db_path, uid, title, notebook_date, day_index, page_count, markdown_path)
  - set_error(db_path, uid, message)
  - all_records(db_path) -> list[dict]
"""

import sqlite3
import logging
from datetime import datetime, timezone
from pathlib import Path

logger = logging.getLogger(__name__)

_CREATE = """
CREATE TABLE IF NOT EXISTS notebooks (
    id                  INTEGER PRIMARY KEY AUTOINCREMENT,
    notebook_uid        TEXT NOT NULL UNIQUE,
    file_hash           TEXT NOT NULL,
    file_mtime          TEXT,
    notebook_date       TEXT,
    day_index           INTEGER,
    title               TEXT,
    last_copied_at      TEXT,
    last_converted_at   TEXT,
    conversion_status   TEXT NOT NULL DEFAULT 'pending',
    page_count          INTEGER,
    markdown_path       TEXT,
    error_message       TEXT
);
"""

# Columns added after the initial release — added via ALTER TABLE if missing.
_MIGRATIONS = [
    "ALTER TABLE notebooks ADD COLUMN file_mtime TEXT",
    "ALTER TABLE notebooks ADD COLUMN notebook_date TEXT",
    "ALTER TABLE notebooks ADD COLUMN day_index INTEGER",
]


def _now() -> str:
    return datetime.now(timezone.utc).isoformat()


def _connect(db_path: str) -> sqlite3.Connection:
    con = sqlite3.connect(db_path)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA journal_mode=WAL")
    return con


def init(db_path: str) -> None:
    """Create the database file and table; apply any pending migrations."""
    Path(db_path).parent.mkdir(parents=True, exist_ok=True)
    with _connect(db_path) as con:
        con.execute(_CREATE)
        for sql in _MIGRATIONS:
            try:
                con.execute(sql)
            except sqlite3.OperationalError:
                pass  # column already exists
    logger.debug("DB ready: %s", db_path)


def needs_conversion(db_path: str, uid: str, file_hash: str) -> bool:
    """
    Return True if the notebook should be (re)converted.
    Skip only when status='done' and the hash is unchanged.
    """
    with _connect(db_path) as con:
        row = con.execute(
            "SELECT file_hash, conversion_status FROM notebooks WHERE notebook_uid = ?",
            (uid,),
        ).fetchone()

    if row is None:
        return True
    if row["file_hash"] != file_hash:
        return True
    # pending / processing (interrupted) / error → retry
    return row["conversion_status"] != "done"


def upsert_copied(db_path: str, uid: str, file_hash: str, file_mtime: str) -> None:
    """Record that the nbk file has been copied locally."""
    with _connect(db_path) as con:
        con.execute(
            """
            INSERT INTO notebooks (notebook_uid, file_hash, file_mtime, last_copied_at, conversion_status)
            VALUES (?, ?, ?, ?, 'pending')
            ON CONFLICT(notebook_uid) DO UPDATE SET
                file_hash         = excluded.file_hash,
                file_mtime        = excluded.file_mtime,
                last_copied_at    = excluded.last_copied_at,
                conversion_status = CASE
                    WHEN notebooks.file_hash != excluded.file_hash THEN 'pending'
                    ELSE notebooks.conversion_status
                END,
                error_message     = CASE
                    WHEN notebooks.file_hash != excluded.file_hash THEN NULL
                    ELSE notebooks.error_message
                END
            """,
            (uid, file_hash, file_mtime, _now()),
        )


def next_index_for_date(db_path: str, date_str: str) -> int:
    """Return the next available 1-based daily index for the given date (YYYY-MM-DD)."""
    with _connect(db_path) as con:
        row = con.execute(
            "SELECT MAX(day_index) FROM notebooks WHERE notebook_date = ?",
            (date_str,),
        ).fetchone()
    current_max = row[0]
    return (current_max or 0) + 1


def set_processing(db_path: str, uid: str) -> None:
    with _connect(db_path) as con:
        con.execute(
            "UPDATE notebooks SET conversion_status = 'processing' WHERE notebook_uid = ?",
            (uid,),
        )


def set_done(
    db_path: str,
    uid: str,
    title: str,
    notebook_date: str,
    day_index: int,
    page_count: int,
    markdown_path: str,
) -> None:
    with _connect(db_path) as con:
        con.execute(
            """
            UPDATE notebooks SET
                conversion_status = 'done',
                last_converted_at = ?,
                title             = ?,
                notebook_date     = ?,
                day_index         = ?,
                page_count        = ?,
                markdown_path     = ?,
                error_message     = NULL
            WHERE notebook_uid = ?
            """,
            (_now(), title, notebook_date, day_index, page_count, markdown_path, uid),
        )


def set_error(db_path: str, uid: str, message: str) -> None:
    with _connect(db_path) as con:
        con.execute(
            """
            UPDATE notebooks SET
                conversion_status = 'error',
                error_message     = ?
            WHERE notebook_uid = ?
            """,
            (message, uid),
        )


def get_record(db_path: str, uid: str) -> dict | None:
    """Return the DB record for a single notebook UID, or None if not found."""
    with _connect(db_path) as con:
        row = con.execute(
            "SELECT * FROM notebooks WHERE notebook_uid = ?", (uid,)
        ).fetchone()
    return dict(row) if row else None


def all_records(db_path: str) -> list[dict]:
    with _connect(db_path) as con:
        rows = con.execute(
            "SELECT * FROM notebooks ORDER BY notebook_date DESC, day_index ASC"
        ).fetchall()
    return [dict(r) for r in rows]
