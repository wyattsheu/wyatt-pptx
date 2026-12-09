#!/usr/bin/env python3
"""Render a deck to images so you can look at it: PPTX -> PDF -> PNG pages and
a contact sheet. Looking is part of the build; a deck that only passed qa.py
has not been reviewed.

    python scripts/render.py talk.pptx                 # all pages + sheet
    python scripts/render.py talk.pptx --pages 3,7     # just these
    python scripts/render.py talk.pptx --cols 4 --dpi 80

Needs LibreOffice (soffice) and PyMuPDF. LibreOffice substitutes fonts it does
not have, so wraps can differ slightly from PowerPoint; judge layout, colour
and density here, and check final line breaks in PowerPoint itself.
"""
from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


def find_soffice() -> str | None:
    for name in ("soffice", "libreoffice"):
        hit = shutil.which(name)
        if hit:
            return hit
    for guess in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                  r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
                  "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if Path(guess).exists():
            return guess
    return None


def to_pdf(deck: Path, out_dir: Path, timeout: int = 180) -> Path:
    wrapper = os.environ.get("WP_SOFFICE_WRAPPER")     # e.g. a sandbox shim script
    profile = Path(tempfile.mkdtemp(prefix="wp-lo-"))
    if wrapper:
        cmd = [sys.executable, wrapper]
    else:
        exe = find_soffice()
        if not exe:
            raise SystemExit("LibreOffice not found. Install it (libreoffice.org), or export a "
                             "PDF from PowerPoint and pass that file to this script.")
        cmd = [exe, f"-env:UserInstallation={profile.as_uri()}"]
    cmd += ["--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(deck)]
    try:
        subprocess.run(cmd, check=True, capture_output=True, timeout=timeout)
    except subprocess.TimeoutExpired:
        raise SystemExit(f"LibreOffice did not finish in {timeout}s. Close other LibreOffice "
                         "windows and retry, or export a PDF from PowerPoint and pass it here.")
    finally:
        shutil.rmtree(profile, ignore_errors=True)
    pdf = out_dir / (deck.stem + ".pdf")
    if not pdf.exists():
        raise SystemExit("LibreOffice produced no PDF")
    return pdf


def images_with_pdftoppm(pdf: Path, out: Path, pages, dpi: int, images: list) -> list[int]:
    """The same page-NN.png files through poppler, for machines without PyMuPDF."""
    from PIL import Image
    with tempfile.TemporaryDirectory(prefix="wp-ppm-") as td:
        subprocess.run(["pdftoppm", "-png", "-r", str(dpi), str(pdf), str(Path(td) / "p")],
                       check=True, capture_output=True)
        made = {int(f.stem.rsplit("-", 1)[1]): f for f in Path(td).glob("p-*.png")}
        want = [int(p) for p in pages.split(",")] if pages else sorted(made)
        bad = [p for p in want if p not in made]
        if bad:
            raise SystemExit(f"deck has {len(made)} pages; no page {bad}")
        for n in want:
            im = Image.open(made[n]).convert("RGB")
            im.save(out / f"page-{n:02d}.png")
            images.append(im)
    return want


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("deck", help=".pptx, or a .pdf already exported from PowerPoint")
    ap.add_argument("--pages", help="comma-separated page numbers (default: all)")
    ap.add_argument("--out", help="output folder (default: <deck>-render next to the deck)")
    ap.add_argument("--dpi", type=int, default=72)
    ap.add_argument("--cols", type=int, default=3, help="contact sheet columns")
    a = ap.parse_args()
    try:
        import pymupdf
    except ImportError:
        pymupdf = None
        if not shutil.which("pdftoppm"):
            raise SystemExit("PyMuPDF is missing: pip install pymupdf (or install poppler's pdftoppm)")
    from PIL import Image

    deck = Path(a.deck).resolve()
    out = Path(a.out) if a.out else deck.with_name(deck.stem + "-render")
    out.mkdir(parents=True, exist_ok=True)
    pdf = deck if deck.suffix.lower() == ".pdf" else to_pdf(deck, out)
    images = []
    if pymupdf is not None:
        doc = pymupdf.open(pdf)
        want = [int(p) for p in a.pages.split(",")] if a.pages else list(range(1, len(doc) + 1))
        bad = [p for p in want if not 1 <= p <= len(doc)]
        if bad:
            raise SystemExit(f"deck has {len(doc)} pages; no page {bad}")
        for n in want:
            pm = doc[n - 1].get_pixmap(dpi=a.dpi)
            im = Image.frombytes("RGB", (pm.width, pm.height), pm.samples)
            im.save(out / f"page-{n:02d}.png")
            images.append(im)
    else:
        want = images_with_pdftoppm(pdf, out, a.pages, a.dpi, images)
    tw = 640
    th = round(tw * images[0].height / images[0].width)
    cols = max(1, min(a.cols, len(images)))
    rows = (len(images) + cols - 1) // cols
    gap = 8
    sheet = Image.new("RGB", (cols * tw + (cols + 1) * gap, rows * th + (rows + 1) * gap), "#888888")
    for k, im in enumerate(images):
        cell = im.resize((tw, th), Image.LANCZOS)
        sheet.paste(cell, (gap + (k % cols) * (tw + gap), gap + (k // cols) * (th + gap)))
    sheet.save(out / "sheet.png")
    print(f"{len(images)} page(s) -> {out}/page-NN.png, contact sheet -> {out / 'sheet.png'}")


if __name__ == "__main__":
    main()
