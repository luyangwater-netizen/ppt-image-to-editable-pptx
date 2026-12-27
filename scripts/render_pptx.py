#!/usr/bin/env python3
"""Render a PPTX to PDF and PNG previews, then create a contact sheet."""

from __future__ import annotations
import argparse
import math
import shutil
import subprocess
from pathlib import Path

from PIL import Image


def parse_args():
    p = argparse.ArgumentParser()
    p.add_argument("pptx")
    p.add_argument("--out-dir", default="rendered")
    p.add_argument("--contact-sheet", default=None)
    p.add_argument("--dpi-scale", type=float, default=1.5)
    return p.parse_args()


def main():
    args = parse_args()
    pptx = Path(args.pptx).resolve()
    out = Path(args.out_dir).resolve()
    out.mkdir(parents=True, exist_ok=True)

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise SystemExit("LibreOffice/soffice not found. Install it to render PPTX previews.")

    proc = subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out), str(pptx)],
        capture_output=True, text=True
    )
    pdf = out / (pptx.stem + ".pdf")
    if not pdf.exists():
        raise SystemExit(f"PDF render failed. stdout={proc.stdout}\\nstderr={proc.stderr}")

    try:
        import fitz
    except ImportError:
        raise SystemExit("PyMuPDF is required: pip install pymupdf")

    doc = fitz.open(pdf)
    pngs = []
    for i, page in enumerate(doc, start=1):
        pix = page.get_pixmap(matrix=fitz.Matrix(args.dpi_scale, args.dpi_scale), alpha=False)
        target = out / f"slide_{i:02d}.png"
        pix.save(target)
        pngs.append(target)

    thumbs = []
    for p in pngs:
        im = Image.open(p).convert("RGB")
        im.thumbnail((800, 450), Image.Resampling.LANCZOS)
        canvas = Image.new("RGB", (820, 480), "white")
        canvas.paste(im, ((820 - im.width)//2, (480 - im.height)//2))
        thumbs.append(canvas)

    cols = 2
    rows = math.ceil(len(thumbs) / cols)
    sheet = Image.new("RGB", (cols * 820, rows * 480), (238, 242, 248))
    for i, im in enumerate(thumbs):
        sheet.paste(im, ((i % cols) * 820, (i // cols) * 480))

    contact = Path(args.contact_sheet).resolve() if args.contact_sheet else out / "contact_sheet.png"
    contact.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(contact)
    print(f"PDF: {pdf}")
    print(f"Rendered slides: {len(pngs)}")
    print(f"Contact sheet: {contact}")


if __name__ == "__main__":
    main()
