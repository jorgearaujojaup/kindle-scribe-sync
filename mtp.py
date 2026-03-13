"""
mtp.py --- MTP transfer from Kindle Scribe via Windows Shell namespace.

Provides:
  - list_notebooks(config) -> list[str]   list of notebook UIDs on device
  - copy_notebook(config, uid) -> Path    copy nbk file locally, return path
  - copy_all(config) -> list[tuple[str, Path]]  copy all notebooks
"""

import logging
import os
import re
import time
from datetime import timezone
from pathlib import Path

import win32com.client
import db as _db

# Valid notebook folder names: UUID only (EBOK annotation folders are excluded)
_NOTEBOOK_RE = re.compile(
    r'^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$',
    re.IGNORECASE,
)

logger = logging.getLogger(__name__)

_THIS_PC = "::{20D04FE0-3AEA-1069-A2D8-08002B30309D}"
_COPY_FLAGS = 4 | 16   # 4 = no progress dialog, 16 = yes to all prompts
_COPY_TIMEOUT = 60     # seconds to wait for each CopyHere to complete


# ---------------------------------------------------------------------------
# Internal helpers
# ---------------------------------------------------------------------------

def _shell():
    return win32com.client.Dispatch("Shell.Application")


def _get_item_mtime(item) -> str | None:
    """
    Try to read the MTP item's modification time.
    Returns an ISO UTC string (seconds precision) or None if unavailable.
    """
    try:
        dt = item.ModifyDate
        if dt is None:
            return None
        return dt.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S+00:00")
    except Exception:
        return None


def _mtime_matches(mtp_mtime: str, db_mtime: str | None) -> bool:
    """Compare mtimes at second precision (ignores sub-second differences)."""
    if not db_mtime:
        return False
    return mtp_mtime[:19] == db_mtime[:19]


def _get_folder(shell, item):
    """Return a Shell Folder for the given item (works for MTP paths)."""
    folder = shell.NameSpace(item.Path)
    if folder is not None:
        return folder
    try:
        return item.GetFolder
    except Exception:
        return None


def _find_child(shell, parent_item, name: str):
    """Case-insensitive child lookup inside a Shell folder item."""
    folder = _get_folder(shell, parent_item)
    if folder is None:
        raise RuntimeError(f"Cannot open folder: {parent_item.Name!r}")
    for child in folder.Items():
        if child.Name.lower() == name.lower():
            return child
    return None


def _list_items(shell, parent_item):
    folder = _get_folder(shell, parent_item)
    if folder is None:
        return []
    return list(folder.Items())


def _copy_here(shell, item, dest_dir: Path) -> Path:
    """
    Copy a Shell item into dest_dir using CopyHere (async).
    Polls until the file appears or the timeout expires.
    Returns the local path of the copied file.
    """
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest_folder = shell.NameSpace(str(dest_dir))
    if dest_folder is None:
        raise RuntimeError(f"Cannot open dest folder: {dest_dir}")

    dest_path = dest_dir / item.Name
    # Remove stale file so we can detect when the new copy arrives
    if dest_path.exists():
        dest_path.unlink()

    dest_folder.CopyHere(item, _COPY_FLAGS)

    deadline = time.monotonic() + _COPY_TIMEOUT
    while not dest_path.exists():
        if time.monotonic() > deadline:
            raise TimeoutError(
                f"CopyHere timed out after {_COPY_TIMEOUT}s: {dest_path}"
            )
        time.sleep(0.5)

    return dest_path


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def _find_kindle(shell, device_name: str):
    """Find the Kindle item under This PC."""
    this_pc = shell.NameSpace(_THIS_PC)
    if this_pc is None:
        raise RuntimeError("Cannot open This PC namespace.")
    for item in this_pc.Items():
        if device_name.lower() in item.Name.lower():
            logger.debug("Found device: %s  path=%s", item.Name, item.Path)
            return item
    raise RuntimeError(
        f"Device {device_name!r} not found. Is the Kindle connected?"
    )


def list_notebooks(config: dict) -> list[str]:
    """
    Return a list of notebook UIDs (folder names) present on the device.
    Skips the .tmp folder.
    """
    shell  = _shell()
    kindle = _find_kindle(shell, config["mtp_device_name"])

    internal  = _find_child(shell, kindle,   "Internal Storage")
    notebooks = _find_child(shell, internal, ".notebooks")
    if notebooks is None:
        raise RuntimeError("'.notebooks' folder not found on device.")

    uids = [
        item.Name
        for item in _list_items(shell, notebooks)
        if item.IsFolder and _NOTEBOOK_RE.match(item.Name)
    ]
    logger.info("Found %d notebook(s) on device.", len(uids))
    return uids


def copy_notebook(config: dict, uid: str) -> Path:
    """
    Copy the nbk file for the given notebook UID to the local source folder.
    Returns the local path: source/{uid}/nbk
    """
    shell  = _shell()
    kindle = _find_kindle(shell, config["mtp_device_name"])

    internal  = _find_child(shell, kindle,   "Internal Storage")
    notebooks = _find_child(shell, internal, ".notebooks")
    nb_folder = _find_child(shell, notebooks, uid)
    if nb_folder is None:
        raise RuntimeError(f"Notebook folder not found on device: {uid}")

    nbk_item = _find_child(shell, nb_folder, "nbk")
    if nbk_item is None:
        raise RuntimeError(f"'nbk' file not found in notebook: {uid}")

    dest_dir  = Path(config["local_source_path"]) / uid
    dest_path = _copy_here(shell, nbk_item, dest_dir)
    logger.info("Copied %s → %s", uid, dest_path)
    return dest_path


def copy_all(config: dict) -> list[tuple[str, Path, str | None]]:
    """
    Copy notebooks from the device that are new or changed.
    Uses DB status + MTP device mtime to skip notebooks that haven't changed.
    Returns a list of (uid, local_nbk_path, device_mtime) for every notebook
    on the device (both copied and skipped).
    device_mtime is the MTP modification time (ISO UTC) used for change detection.
    """
    db_path = config.get("sqlite_db_path")

    shell  = _shell()
    kindle = _find_kindle(shell, config["mtp_device_name"])

    internal  = _find_child(shell, kindle,   "Internal Storage")
    notebooks = _find_child(shell, internal, ".notebooks")

    nb_items = [
        item for item in _list_items(shell, notebooks)
        if item.IsFolder and _NOTEBOOK_RE.match(item.Name)
    ]
    logger.info("Found %d notebook(s) on device.", len(nb_items))

    results = []
    skipped = 0
    for nb_item in nb_items:
        uid = nb_item.Name
        try:
            nbk_item = _find_child(shell, nb_item, "nbk")
            if nbk_item is None:
                logger.warning("%s: no 'nbk' file found, skipping.", uid)
                continue

            dest_dir    = Path(config["local_source_path"]) / uid
            dest_path   = dest_dir / "nbk"
            device_mtime = _get_item_mtime(nbk_item)

            # Skip copy if DB says done and device mtime is unchanged
            if db_path and dest_path.exists() and device_mtime:
                record = _db.get_record(db_path, uid)
                if (record
                        and record.get("conversion_status") == "done"
                        and _mtime_matches(device_mtime, record.get("file_mtime"))):
                    logger.debug("  = %s (unchanged)", uid)
                    skipped += 1
                    results.append((uid, dest_path, device_mtime))
                    continue

            dest_path = _copy_here(shell, nbk_item, dest_dir)
            logger.info("  ↓ %s", uid)
            results.append((uid, dest_path, device_mtime))
        except Exception as exc:
            logger.error("  ✗ %s: %s", uid, exc)

    if skipped:
        logger.info("Skipped %d unchanged notebook(s).", skipped)
    return results
