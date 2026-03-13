"""
converter.py --- Convert a Kindle nbk file to SVG pages via Calibre, with optional OCR.

Provides:
  - convert(config, uid, nbk_path) -> ConversionResult

Steps:
  1. Copy nbk → work/{uid}.kfx
  2. Run ebook-convert {uid}.kfx {uid}.epub
  3. Extract title and SVG pages from the EPUB (spine order)
  4. Write SVGs to obsidian_images_path
  5. Optionally rasterise each SVG and run Tesseract OCR
  6. Clean up .kfx and .epub from work/
"""

import logging
import os
import shutil
import subprocess
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from xml.etree import ElementTree as ET

logger = logging.getLogger(__name__)

_OPF_NS = {
    "opf": "http://www.idpf.org/2007/opf",
    "dc":  "http://purl.org/dc/elements/1.1/",
}


@dataclass
class ConversionResult:
    uid:        str
    title:      str
    page_count: int
    svg_paths:  list[Path] = field(default_factory=list)
    ocr_texts:  list[str]  = field(default_factory=list)  # one entry per page, "" if skipped


# ---------------------------------------------------------------------------
# Calibre conversion
# ---------------------------------------------------------------------------

def _run_calibre(calibre_bin: str, kfx_path: Path, epub_path: Path) -> None:
    result = subprocess.run(
        [calibre_bin, str(kfx_path), str(epub_path)],
        capture_output=True,
        text=True,
    )
    if result.returncode != 0:
        raise RuntimeError(
            f"ebook-convert failed (exit {result.returncode}):\n{result.stderr[-2000:]}"
        )


def _extract_epub(epub_path: Path, uid: str, images_dir: Path) -> tuple[str, list[Path]]:
    """
    Parse the EPUB, extract title and SVGs in spine order.
    Returns (title, [svg_path, …]).
    """
    images_dir.mkdir(parents=True, exist_ok=True)

    with zipfile.ZipFile(epub_path) as zf:
        opf_text = zf.read("content.opf").decode("utf-8")
        root     = ET.fromstring(opf_text)

        title = (root.findtext(".//dc:title", namespaces=_OPF_NS) or "").strip()
        if not title:
            title = uid
            logger.warning("%s: no title in EPUB, using UID.", uid)

        manifest = {
            item.get("id"): item.get("href")
            for item in root.findall(".//opf:manifest/opf:item", _OPF_NS)
        }
        spine_idrefs = [
            ref.get("idref")
            for ref in root.findall(".//opf:spine/opf:itemref", _OPF_NS)
        ]

        svg_paths = []
        page_num  = 0

        for idref in spine_idrefs:
            href = manifest.get(idref, "")
            if not href.endswith(".xhtml"):
                continue
            svg_zip_path = f"OEBPS/{Path(href.replace('.xhtml', '.svg')).name}"
            if svg_zip_path not in zf.namelist():
                continue

            page_num += 1
            out_path = images_dir / f"{uid}-p{page_num:03d}.svg"
            with zf.open(svg_zip_path) as src, open(out_path, "wb") as dst:
                shutil.copyfileobj(src, dst)
            svg_paths.append(out_path)

    if not svg_paths:
        raise RuntimeError("No SVG pages found in EPUB.")

    logger.info("%s: %d page(s) extracted.", uid, len(svg_paths))
    return title, svg_paths


# ---------------------------------------------------------------------------
# OCR
# ---------------------------------------------------------------------------

def _find_rasteriser(config: dict) -> str | None:
    """
    Return the command to use for SVG→PNG rasterisation, or None if unavailable.
    Tries inkscape first, then imagemagick.
    """
    inkscape = config.get("inkscape_cmd", "")
    if inkscape and Path(inkscape).exists():
        return ("inkscape", inkscape)

    magick = config.get("imagemagick_cmd", "magick")
    try:
        subprocess.run([magick, "--version"], capture_output=True, check=True)
        return ("imagemagick", magick)
    except (FileNotFoundError, subprocess.CalledProcessError):
        pass

    return None


def _rasterise_inkscape_batch(cmd: str, jobs: list[tuple[Path, Path]], width: int) -> None:
    """
    Rasterise multiple SVGs in a single Inkscape process.
    Uses --export-width (pixels) instead of --export-dpi because Kindle SVGs use
    a large coordinate space (15624×20832 units) that makes DPI-based sizing enormous.
    jobs: list of (svg_path, png_path) pairs.
    """
    svg_paths = [svg for svg, _ in jobs]
    subprocess.run(
        [cmd, f"--export-width={width}", "--export-type=png"] + [str(s) for s in svg_paths],
        capture_output=True, check=True,
        timeout=120 + 60 * len(jobs),
    )
    # Move the PNGs (created next to SVGs) to the requested target paths
    for svg_path, png_path in jobs:
        produced = svg_path.with_suffix(".png")
        if produced.exists():
            produced.replace(png_path)


def _rasterise(rasteriser: tuple, svg_path: Path, png_path: Path, dpi: int) -> None:
    kind, cmd = rasteriser
    if kind == "inkscape":
        subprocess.run(
            [cmd,
             f"--export-filename={png_path}",
             f"--export-dpi={dpi}",
             "--export-type=png",
             str(svg_path)],
            capture_output=True, check=True,
        )
    else:  # imagemagick
        subprocess.run(
            [cmd, "convert", f"-density={dpi}", str(svg_path), str(png_path)],
            capture_output=True, check=True,
        )


def _ocr_page(png_path: Path, tesseract_cmd: str, lang: str) -> str:
    """Run Tesseract on a PNG and return the extracted text."""
    out_base = png_path.with_suffix("")
    result = subprocess.run(
        [tesseract_cmd, str(png_path), str(out_base), "-l", lang],
        capture_output=True, text=True,
    )
    txt_path = out_base.with_suffix(".txt")
    if txt_path.exists():
        text = txt_path.read_text(encoding="utf-8", errors="replace").strip()
        txt_path.unlink()
        return text
    logger.warning("Tesseract produced no output for %s: %s", png_path.name, result.stderr[:200])
    return ""


def _ocr_pages(
    svg_paths: list[Path],
    work_dir: Path,
    config: dict,
) -> list[str]:
    """
    Rasterise each SVG to a temporary PNG and run OCR.
    For Inkscape, all pages are rasterised in a single process (--shell mode).
    Returns a list of OCR strings (one per page, "" if skipped or failed).
    """
    tesseract = config.get("tesseract_cmd", "")
    if not tesseract or not Path(tesseract).exists():
        logger.info("OCR skipped: tesseract_cmd not configured or not found.")
        return [""] * len(svg_paths)

    rasteriser = _find_rasteriser(config)
    if rasteriser is None:
        logger.warning(
            "OCR skipped: no SVG rasteriser found. "
            "Install Inkscape or ImageMagick and set inkscape_cmd / imagemagick_cmd in config."
        )
        return [""] * len(svg_paths)

    lang  = config.get("tesseract_lang", "eng")
    dpi   = config.get("ocr_dpi", 150)
    # Kindle SVGs use a 15624×20832 unit space; use pixel width for Inkscape
    ocr_width = config.get("ocr_width", 1560)
    kind, cmd = rasteriser

    # Build PNG paths for all pages
    png_paths = [work_dir / (svg.stem + "_ocr.png") for svg in svg_paths]

    # Rasterise all pages — Inkscape batch (one process), ImageMagick per-file
    try:
        if kind == "inkscape":
            jobs = list(zip(svg_paths, png_paths))
            logger.debug("Inkscape batch: rasterising %d page(s) @ %dpx wide …", len(jobs), ocr_width)
            _rasterise_inkscape_batch(cmd, jobs, ocr_width)
        else:
            for svg_path, png_path in zip(svg_paths, png_paths):
                _rasterise(rasteriser, svg_path, png_path, dpi)
    except Exception as exc:
        logger.warning("Rasterisation failed: %s", exc)
        return [""] * len(svg_paths)

    # OCR each PNG
    texts = []
    for svg_path, png_path in zip(svg_paths, png_paths):
        try:
            if not png_path.exists():
                logger.warning("PNG not created for %s, skipping OCR.", svg_path.name)
                texts.append("")
                continue
            text = _ocr_page(png_path, tesseract, lang)
            texts.append(text)
            logger.debug("OCR %s: %d chars", svg_path.name, len(text))
        except Exception as exc:
            logger.warning("OCR failed for %s: %s", svg_path.name, exc)
            texts.append("")
        finally:
            if png_path.exists():
                png_path.unlink()

    return texts


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def convert(config: dict, uid: str, nbk_path: Path) -> ConversionResult:
    """
    Convert a local nbk file to SVG pages with optional OCR.
    Raises RuntimeError on conversion failure.
    """
    work_dir   = Path(config["work_path"])
    images_dir = Path(config["obsidian_images_path"])
    calibre    = config["calibre_convert"]

    work_dir.mkdir(parents=True, exist_ok=True)

    kfx_path  = work_dir / f"{uid}.kfx"
    epub_path = work_dir / f"{uid}.epub"

    try:
        shutil.copy2(nbk_path, kfx_path)

        logger.info("%s: running ebook-convert …", uid)
        _run_calibre(calibre, kfx_path, epub_path)

        title, svg_paths = _extract_epub(epub_path, uid, images_dir)

        ocr_texts = _ocr_pages(svg_paths, work_dir, config)

    finally:
        for p in (kfx_path, epub_path):
            if p.exists():
                p.unlink()

    return ConversionResult(
        uid=uid,
        title=title,
        page_count=len(svg_paths),
        svg_paths=svg_paths,
        ocr_texts=ocr_texts,
    )
