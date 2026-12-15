#!/usr/bin/env python3
"""pdf_tools.py — browse a paper's pages and cut figures out of it.

    python pdf_tools.py pages PDF FIRST LAST [--cols 2] [--width 700] [--out pages.png]
        montage of pages FIRST..LAST (1-based), to look for usable figures
    python pdf_tools.py crop PDF PAGE X0 Y0 X1 Y1 OUT.png [--dpi 300]
        cut a figure; the box is given as fractions (0-1) of the page width and height,
        read off a page rendered with `pages PDF PAGE PAGE --cols 1 --width 1000`

Cut the figure without its caption, then look at every crop: neighbouring text or panels, flattened circles,
cut-off legends, watermarks. Record the page and box of each crop in a crop_figures.py kept with the build scripts.
"""
import argparse
from pathlib import Path
import sys

try:
    import pymupdf
except ImportError:  # PyMuPDF before 1.24
    import fitz as pymupdf
from PIL import Image


def pages(pdf, first, last, cols=2, width=700, out=None):
    if first < 1 or last < first:
        sys.exit(f"invalid page range {first}-{last}: first must be >= 1 and <= last")
    ims = []
    with pymupdf.open(pdf) as doc:
        total = len(doc)
        for p in range(first - 1, min(last, total)):
            page = doc[p]
            z = width / page.rect.width
            pix = page.get_pixmap(matrix=pymupdf.Matrix(z, z))
            ims.append(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
    if not ims:
        sys.exit(f"no pages {first}-{last} in {pdf} ({total} pages)")
    w, h = max(i.width for i in ims), max(i.height for i in ims)
    rows = (len(ims) + cols - 1) // cols
    sheet = Image.new("RGB", (w * cols, h * rows), "white")
    for k, im in enumerate(ims):
        sheet.paste(im, ((k % cols) * w, (k // cols) * h))
    out = out or f"pages_{first}_{last}.png"
    Path(out).parent.mkdir(parents=True, exist_ok=True)
    sheet.save(out)
    print(out, sheet.size, "pages in pdf:", total)


def crop(pdf, page, x0, y0, x1, y1, out, dpi=300):
    if not (0 <= x0 < x1 <= 1 and 0 <= y0 < y1 <= 1):
        sys.exit(f"invalid crop box ({x0}, {y0}, {x1}, {y1}): expected 0 <= x0 < x1 <= 1 and 0 <= y0 < y1 <= 1")
    with pymupdf.open(pdf) as doc:
        if not (1 <= page <= len(doc)):
            sys.exit(f"page {page} out of range 1..{len(doc)} in {pdf}")
        pg = doc[page - 1]
        r = pg.rect
        clip = pymupdf.Rect(r.x0 + x0 * r.width, r.y0 + y0 * r.height, r.x0 + x1 * r.width, r.y0 + y1 * r.height)
        pix = pg.get_pixmap(matrix=pymupdf.Matrix(dpi / 72, dpi / 72), clip=clip)
    Path(out).parent.mkdir(parents=True, exist_ok=True)
    pix.save(out)
    print(out, pix.width, pix.height)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("pages")
    p.add_argument("pdf")
    p.add_argument("first", type=int)
    p.add_argument("last", type=int)
    p.add_argument("--cols", type=int, default=2)
    p.add_argument("--width", type=int, default=700)
    p.add_argument("--out")
    c = sub.add_parser("crop")
    c.add_argument("pdf")
    c.add_argument("page", type=int)
    c.add_argument("box", type=float, nargs=4, metavar=("X0", "Y0", "X1", "Y1"))
    c.add_argument("out")
    c.add_argument("--dpi", type=int, default=300)
    a = ap.parse_args()
    if a.cmd == "pages":
        pages(a.pdf, a.first, a.last, a.cols, a.width, a.out)
    else:
        crop(a.pdf, a.page, *a.box, a.out, a.dpi)


if __name__ == "__main__":
    main()
