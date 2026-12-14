#!/usr/bin/env python3
"""check_pdf.py: render a report and check its page layout.

    python check_pdf.py report.docx            # LibreOffice → PDF (TOC refreshed) in the work folder, then check
    python check_pdf.py report.pdf             # LaTeX output: check only
    python check_pdf.py report.pdf --sheet     # also write contact sheets sheet*.png to the work folder
    python check_pdf.py report.pdf --pages 5-9 # also write full-size PNGs of those pages
    python check_pdf.py report.docx --pdf out/report.pdf   # also keep the rendered PDF there (a deliverable)

Everything this script writes goes to --out (default: <system temp>/academic-report/<name>), never next to the
report, so the user's folder only holds the deliverables.

Per page it reports the blank space left at the bottom of the text block and flags:
  FAIL  a page that holds only figures or tables (no body text)
  FAIL  a figure or table that interrupts a paragraph: the previous page ends mid-sentence
        and the text after the float continues that sentence
  FAIL  a caption split from its float: a figure caption at the top of a page under a figure on the
        previous page, or a table caption at the bottom of a page with its table on the next
  WARN  a gap of more than --gap cm (default 4) that is not the end of a chapter
  WARN  fallback or non-embedded fonts (the fonts you asked for are not installed)
Exit code 1 when there is a FAIL.
"""
import argparse
import glob
import os
import re
import shutil
import subprocess
import sys
import tempfile
from collections import Counter
from pathlib import Path

import pymupdf

CM = 72 / 2.54
END = tuple("。．.！？!?：:；;）)”」") + ("……",)
CAPTION = re.compile(r"^\s*(图|表|Fig\.?|Figure|Table)\s*[A-Z]?\d+([.\-]\d+)?")
FALLBACK = ("DejaVu", "Liberation", "Droid", "Noto", "OpenSymbol", "AR PL", "Nimbus", "FreeSerif", "WenQuanYi")


def lo_python():
    """A Python interpreter that can import uno (LibreOffice's own one first)."""
    cands = glob.glob("/opt/libreoffice*/program/python") + glob.glob("/usr/lib/libreoffice/program/python") + \
        ["/Applications/LibreOffice.app/Contents/Resources/python",
         r"C:\Program Files\LibreOffice\program\python.exe"]
    for c in cands + [shutil.which("python3") or ""]:
        if c and os.path.exists(c) and subprocess.run([c, "-c", "import uno"], capture_output=True).returncode == 0:
            return c
    return None


def to_pdf(docx, out):
    pdf = out / (docx.stem + ".pdf")
    py = lo_python()
    if py:
        subprocess.run([py, str(Path(__file__).with_name("lo_export.py")), str(docx), str(pdf)], check=True)
    else:
        print("WARN  no Python with the LibreOffice uno module: the TOC in the preview is not refreshed")
        exe = shutil.which("soffice") or shutil.which("libreoffice")
        if not exe:
            sys.exit("LibreOffice is needed to render .docx (or export the PDF from Word and check that)")
        subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", str(out), str(docx)],
                       check=True, capture_output=True)
    return pdf


def boxes(page):
    """Text lines and image/drawing boxes of a page: (y0, y1, x0, kind, text, size)."""
    out = []
    for b in page.get_text("dict")["blocks"]:
        if b["type"] == 1:
            out.append((b["bbox"][1], b["bbox"][3], b["bbox"][0], "img", "", 0))
            continue
        for ln in b["lines"]:
            text = "".join(s["text"] for s in ln["spans"]).strip()
            if text:
                size = max(s["size"] for s in ln["spans"])
                out.append((ln["bbox"][1], ln["bbox"][3], ln["bbox"][0], "txt", text, size))
    for d in page.get_drawings():
        r = d["rect"]
        if r.width > 0.3 * page.rect.width and r.height > 2 * CM:  # a vector figure, not a rule
            out.append((r.y0, r.y1, r.x0, "img", "", 0))
    return sorted(out)


def furniture(pages):
    """Running headers and footers: the top-most and bottom-most lines that sit at the same height on many pages
    (their text may change, e.g. the chapter name), plus bare page numbers."""
    edge = Counter()
    for bx in pages:
        txt = [b for b in bx if b[3] == "txt"]
        if txt:
            edge[round(txt[0][0])] += 1
            edge[round(txt[-1][0])] += 1
    fixed = {y for y, n in edge.items() if n >= max(3, len(pages) // 3)}
    return lambda b: b[3] == "txt" and (round(b[0]) in fixed or re.fullmatch(r"[ivxlcdmIVXLCDM\d\s\-–]+", b[4]))


def check(pdf, gap_cm, first):
    doc = pymupdf.open(pdf)
    pages = [boxes(p) for p in doc]
    is_furn = furniture(pages)
    body = [[b for b in bx if not is_furn(b)] for bx in pages]
    chars = Counter()
    for bx in body:
        for b in bx:
            if b[3] == "txt":
                chars[round(b[5])] += len(b[4])
    body_size = chars.most_common(1)[0][0]
    text_bottom = max(max(b[1] for b in bx) for bx in body if bx)
    left = Counter(round(b[2]) for bx in body for b in bx if b[3] == "txt").most_common(1)[0][0]
    fails = warns = 0
    print(f"{pdf}: {len(doc)} pages, body text {body_size} pt, text block bottom {text_bottom / CM:.1f} cm")
    for i, bx in enumerate(body):
        if i + 1 < first or not bx:
            continue
        gap = (text_bottom - max(b[1] for b in bx)) / CM
        txt = [b for b in bx if b[3] == "txt" and not CAPTION.match(b[4])]
        imgs = [b for b in bx if b[3] == "img"]
        prose = [b for b in txt if abs(b[5] - body_size) < 0.6]
        nxt = body[i + 1] if i + 1 < len(body) else []
        next_is_chapter = bool(nxt) and next((b for b in nxt if b[3] == "txt"), (0, 0, 0, "", "", 0))[5] > body_size + 2
        flags = []
        if imgs and len(prose) <= 1:
            flags.append("FAIL figure/table alone on a page")
        if imgs and i > 0 and body[i - 1]:
            prev_txt = [b for b in body[i - 1] if b[3] == "txt"]
            first_el = bx[0]
            after = [b for b in txt if b[0] > max(b2[1] for b2 in imgs)]
            if prev_txt and first_el[3] == "img" and not prev_txt[-1][4].endswith(END) \
                    and abs(prev_txt[-1][5] - body_size) < 0.6 and after and abs(after[0][2] - left) < 3:
                flags.append("FAIL float at the top of the page interrupts a paragraph running over from the "
                             f"previous page (…{prev_txt[-1][4][-12:]})")
        if i > 0 and body[i - 1] and bx[0][3] == "txt" and re.match(r"\s*(图|Fig)", bx[0][4]) \
                and CAPTION.match(bx[0][4]) and body[i - 1][-1][3] == "img":
            flags.append(f"FAIL caption {CAPTION.match(bx[0][4])[0]} is on a different page from its figure")
        last = bx[-1]
        if last[3] == "txt" and re.match(r"\s*(表|Table)", last[4]) and CAPTION.match(last[4]) and nxt:
            flags.append(f"FAIL table caption {CAPTION.match(last[4])[0]} at the bottom of the page, table on the next")
        if gap > gap_cm and not next_is_chapter and i + 1 < len(body):
            flags.append(f"WARN {gap:.1f} cm blank at the bottom")
        fails += sum(f.startswith("FAIL") for f in flags)
        warns += sum(f.startswith("WARN") for f in flags)
        caps = " ".join(CAPTION.match(b[4])[0].replace(" ", "") for b in bx if b[3] == "txt" and CAPTION.match(b[4]))
        print(f"p{i + 1:>3}  gap {gap:4.1f} cm  {caps:<24} {'; '.join(flags)}")
    fonts = {(f[3].split("+")[-1], f[1]) for p in doc for f in p.get_fonts()}  # (name, file type)
    for name, ext in sorted(fonts):
        if ext == "n/a":
            print(f"WARN  font {name} is not embedded")
            warns += 1
        elif any(name.replace(" ", "").startswith(fb.replace(" ", "")) for fb in FALLBACK):
            print(f"WARN  fallback font {name}: install the font the document asks for, unless it is intended")
            warns += 1
    print(f"{fails} FAIL, {warns} WARN")
    return fails


def previews(pdf, sheet, pages, out):
    doc = pymupdf.open(pdf)
    if pages:
        a, _, b = pages.partition("-")
        for k in range(int(a), int(b or a) + 1):
            doc[k - 1].get_pixmap(dpi=110).save(out / f"page{k:03d}.png")
    if sheet:
        from PIL import Image
        thumbs = []
        for p in doc:
            pix = p.get_pixmap(dpi=40)
            thumbs.append(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
        w, h, cols = thumbs[0].width, thumbs[0].height, 6
        for s in range(0, len(thumbs), 24):
            chunk = thumbs[s:s + 24]
            img = Image.new("RGB", (w * cols, h * ((len(chunk) + cols - 1) // cols)), "#888")
            for k, t in enumerate(chunk):
                img.paste(t, ((k % cols) * w, (k // cols) * h))
            img.save(out / f"sheet{s // 24 + 1}.png")
    print("previews in", out)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file")
    ap.add_argument("--gap", type=float, default=4.0, help="warn above this blank space (cm)")
    ap.add_argument("--first", type=int, default=1, help="first page to check (skip cover and front matter)")
    ap.add_argument("--sheet", action="store_true")
    ap.add_argument("--pages", default="")
    ap.add_argument("--out", help="work folder for the rendered PDF and previews (default: system temp)")
    ap.add_argument("--pdf", help="also copy the PDF rendered from a .docx to this path")
    a = ap.parse_args()
    f = Path(a.file).resolve()
    out = Path(a.out or Path(tempfile.gettempdir()) / "academic-report" / f.stem).resolve()
    out.mkdir(parents=True, exist_ok=True)
    pdf = to_pdf(f, out) if f.suffix.lower() == ".docx" else f
    if a.pdf and pdf != f:
        shutil.copyfile(pdf, a.pdf)
    fails = check(pdf, a.gap, a.first)
    if a.sheet or a.pages:
        previews(pdf, a.sheet, a.pages, out)
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
