#!/usr/bin/env python3
"""Render screenshot PDFs (from make_screenshots.ps1) to PNG.

Each PDF page is rendered at print resolution (300 DPI) with its
aspect ratio preserved — no stretching.  White page margins (and the
Excel print footer band at the bottom of each page) are trimmed.
Multi-page sheets (the tall Analysis and Guide sheets) are split into
two stacked images — ``<name>.png`` and ``<name>-continued.png`` — so
the text stays readable when the images are shown inline in the README.

Requires PyMuPDF and Pillow::

    pip install PyMuPDF Pillow
    python scripts/render_screenshots.py
"""

from __future__ import annotations

import argparse
from pathlib import Path

import pymupdf
from PIL import Image

FOOTER_FRACTION = 0.94  # bottom band reserved for the Excel print footer
HEADER_FRACTION = 0.025  # top band reserved for the Excel print header
PAD = 24


def _trim(image: Image.Image) -> Image.Image:
    """Crop white margins, ignoring the print header/footer bands."""
    width, height = image.size
    region = image.crop((0, int(height * HEADER_FRACTION), width,
                         int(height * FOOTER_FRACTION)))
    gray = region.convert("L").point(lambda p: 255 if p < 248 else 0)
    bbox = gray.getbbox()
    if not bbox:
        return region
    left = max(0, bbox[0] - PAD)
    upper = max(0, bbox[1] - PAD)
    right = min(width, bbox[2] + PAD)
    lower = min(region.height, bbox[3] + PAD)
    return _drop_sparse_top(region.crop((left, upper, right, lower)))


def _drop_sparse_top(image: Image.Image) -> Image.Image:
    """Drop faint print-header remnants above the sheet's title bar.

    The first content row of every captured sheet is a solid title
    band (nearly all pixels dark); anything sparser above it is a
    leftover of Excel's print header area and is cropped away.
    """
    gray = image.convert("L")
    width, height = gray.size
    y = 0
    while y < min(height, 300):
        hist = gray.crop((0, y, width, y + 1)).histogram()
        if sum(hist[:200]) > width * 0.05:
            break
        y += 1
    if 0 < y <= 300:
        return image.crop((0, y, width, height))
    return image


def _stitch(pages: list[Image.Image]) -> Image.Image:
    width = max(p.width for p in pages)
    height = sum(p.height for p in pages)
    merged = Image.new("RGB", (width, height), "white")
    y = 0
    for page_image in pages:
        merged.paste(page_image, (0, y))
        y += page_image.height
    return merged


def render_pdf(pdf_path: Path, out_dir: Path, dpi: int = 300) -> list[Path]:
    doc = pymupdf.open(pdf_path)
    zoom = dpi / 72.0
    pages = []
    for page in doc:
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
        image = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        pages.append(_trim(image))
    doc.close()

    written: list[Path] = []
    if len(pages) <= 1:
        targets = [(pdf_path.stem + ".png", pages[0])]
    else:
        half = (len(pages) + 1) // 2
        targets = [
            (pdf_path.stem + ".png", _stitch(pages[:half])),
            (pdf_path.stem + "-continued.png", _stitch(pages[half:])),
        ]
    for name, image in targets:
        out_path = out_dir / name
        image.save(out_path, "PNG")
        written.append(out_path)
        print(f"{pdf_path.name} -> {name} ({image.width}x{image.height})")
    return written


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    root = Path(__file__).resolve().parent.parent
    parser.add_argument("--pdf-dir", type=Path, default=root / "screenshots" / "_pdf")
    parser.add_argument("--out-dir", type=Path, default=root / "screenshots")
    parser.add_argument("--dpi", type=int, default=300)
    args = parser.parse_args()
    pdfs = sorted(args.pdf_dir.glob("*.pdf"))
    if not pdfs:
        print(f"No PDFs found in {args.pdf_dir}")
        return 1
    for pdf in pdfs:
        render_pdf(pdf, args.out_dir, args.dpi)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
