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
  FAIL  more than --gap cm (default 3) blank at the bottom of a page whose next page does not start a chapter
        or section, naming the figure or table that did not fit when one opens the next page
  FAIL  a blank band of more than --gap cm inside the text of a page (outside figures)
  FAIL  a figure or table placed before the text first mentions it, or never mentioned
  WARN  a figure or table two or more pages after its first mention
  FAIL  a table running over from the previous page without 续表 / "Table n (continued)" at its top
  FAIL  a keywords line (关键词, Keywords) indented, or on another page than its abstract heading
  WARN  fallback or non-embedded fonts (the fonts you asked for are not installed)
Pages before --first (cover, declaration) are not checked.
Exit code 1 when there is a FAIL.
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from itertools import pairwise
from pathlib import Path

import numpy as np
import pymupdf

import lo_export
from audit_report import MENTION, mentioned

CM = 72 / 2.54
END = tuple("。．.！？!?：:；;）)”」") + ("……",)
CAPTION = re.compile(r"^\s*(图|表|Fig\.?|Figure|Table)\s*[A-Z]?\d+([.\-]\d+)?")
LEADER = re.compile(r"(?:\.\s?){3,}\s*\d+\s*$|[…·]{2,}\s*\d+\s*$")  # list of figures: dot leaders, page
HEADFONT = re.compile(r"Bold|Hei|Black|Heavy|黑")
CONTINUED = re.compile(r"^\s*(续表|接上页|（接上页）|接第|Table\s+[A-Z]?\d+.*\(continued|\(continued)", re.I)
KEYWORDS = re.compile(r"^\s*(关键词|关键字|Key\s*words)\s*[：:]", re.I)
ABSTRACT_HEAD = re.compile(r"^\s*(摘\s*要|中文摘要|英文摘要|ABSTRACT|Abstract)\s*$")
FALLBACK = ("DejaVu", "Liberation", "Droid", "Noto", "OpenSymbol", "AR PL", "Nimbus", "FreeSerif", "WenQuanYi")


_WEB_OR_MAIL = re.compile(r"^(?:https?|mailto):", re.I)
_RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def sanitize_ooxml_links(src, dst):
    """Strip external non-http(s)/mailto targets in .rels before passing OOXML to LibreOffice."""
    src, dst = Path(src), Path(dst)
    if not src.is_file() or not zipfile.is_zipfile(src):
        return src
    rewritten = {}
    with zipfile.ZipFile(src, "r") as zin:
        for name in zin.namelist():
            if not name.endswith(".rels"):
                continue
            raw = zin.read(name)
            try:
                root = ET.fromstring(raw)
            except ET.ParseError:
                rewritten[name] = f'<Relationships xmlns="{_RELS_NS}"/>'.encode("utf-8")
                continue
            changed = False
            for elem in root.iter():
                if elem.get("TargetMode", "Internal") == "Internal":
                    continue
                if _WEB_OR_MAIL.match(elem.get("Target", "")):
                    continue
                elem.set("TargetMode", "External")
                elem.set("Target", "about:blank")
                changed = True
            if changed:
                for elem in root.iter():
                    elem.tag = elem.tag.rsplit("}", 1)[-1]
                root.set("xmlns", _RELS_NS)
                rewritten[name] = ET.tostring(root, encoding="utf-8")
        if not rewritten:
            return src
        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.is_dir():
                    continue
                zout.writestr(item, rewritten.get(item.filename, zin.read(item.filename)))
    return dst


def to_pdf(docx, out):
    pdf = out / (docx.stem + ".pdf")
    with tempfile.TemporaryDirectory(prefix="lo_check_") as tmp:
        safe_docx = sanitize_ooxml_links(docx, Path(tmp) / docx.name)
        if not lo_export.run(safe_docx, pdf):
            print("WARN  no Python with the LibreOffice uno module: the TOC in the preview is not refreshed")
            exe = shutil.which("soffice") or shutil.which("libreoffice")
            if not exe:
                sys.exit("LibreOffice is needed to render .docx (or export the PDF from Word and check that)")
            profile = Path(tmp, "profile").resolve().as_uri()
            env = {**os.environ, "SAL_USE_VCLPLUGIN": "svp"}
            subprocess.run([exe, f"-env:UserInstallation={profile}", "--headless", "--norestore", "--nologo",
                            "--convert-to", "pdf", "--outdir", str(out), str(safe_docx)],
                           check=True, capture_output=True, env=env)
            rendered = out / (safe_docx.stem + ".pdf")
            if rendered != pdf and rendered.exists():
                shutil.move(rendered, pdf)
    return pdf


def boxes(page):
    """Text lines and image/drawing boxes of a page: (y0, y1, x0, kind, text, size, heading-font)."""
    out = []
    for b in page.get_text("dict")["blocks"]:
        if b["type"] == 1:
            out.append((b["bbox"][1], b["bbox"][3], b["bbox"][0], "img", "", 0, False))
            continue
        for ln in b["lines"]:
            text = "".join(s["text"] for s in ln["spans"]).strip()
            if text:
                size = max(s["size"] for s in ln["spans"])
                head = all(s["flags"] & 16 or HEADFONT.search(s["font"]) for s in ln["spans"] if s["text"].strip())
                out.append((ln["bbox"][1], ln["bbox"][3], ln["bbox"][0], "txt", text, size, head))
    for d in page.get_drawings():
        r = d["rect"]
        if r.width > 0.3 * page.rect.width and r.height > 2 * CM:  # a vector figure, not a rule
            out.append((r.y0, r.y1, r.x0, "img", "", 0, False))
    return sorted(out)


def ink_rows(page, top, bottom, dpi=36):
    """Heights (pt) between top and bottom of the pixel rows that carry any ink, 1 cm side margins left out."""
    pix = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY)
    a = np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.stride)[:, :pix.width]
    m = round(dpi / 2.54)
    ys = np.flatnonzero((a[:, m:-m] < 245).any(axis=1)) * 72 / dpi
    return ys[(ys >= top - 1) & (ys <= bottom + 1)]


def rules(page):
    """Heights of the horizontal rules on a page (table borders)."""
    w = page.rect.width
    return [d["rect"].y0 for d in page.get_drawings() if d["rect"].width > 0.3 * w and d["rect"].height < 3]


def furniture(pages):
    """Running headers and footers: the top-most and bottom-most lines that sit at the same height on many pages
    and are set smaller than the body text or repeat word for word (a header may change with the chapter name),
    plus bare page numbers. Documents without headers keep their first lines (headings, body text)."""
    size = Counter(round(b[5]) for bx in pages for b in bx if b[3] == "txt").most_common(1)
    edge, words = Counter(), Counter()
    for bx in pages:
        txt = [b for b in bx if b[3] == "txt"]
        for b in txt[:1] + txt[-1:]:
            edge[round(b[0])] += 1
            words[b[4]] += 1
    fixed = {y for y, n in edge.items() if n >= max(3, len(pages) // 3)}
    return lambda b: b[3] == "txt" and (round(b[0]) in fixed and (b[5] < size[0][0] - 0.5 or words[b[4]] > 1)
                                        or re.fullmatch(r"[ivxlcdmIVXLCDM\d\s\-–]+", b[4]))


def caption(b):
    """('fig' or 'tab', number) of a caption line, else None."""
    m = CAPTION.match(b[4]) if b[3] == "txt" else None
    return m and ("fig" if m[1][0] in "图F" else "tab", re.search(r"[A-Z]?\d+(?:[.\-]\d+)?", m[0][len(m[1]):])[0])


def float_order(doc, body, first):
    """FAIL lines for floats that come before their first mention in the text, or are never mentioned.

    A float is a figure caption right under an image or a table caption right above a rule, so entries in
    a list of figures do not count; the float starts at the top of the image or of the table caption."""
    floats, lines = {}, []
    for i, bx in enumerate(body):
        rl = rules(doc[i])
        for j, b in enumerate(bx):
            cap = caption(b)
            if cap and cap[0] == "fig" and j and bx[j - 1][3] == "img" and b[0] - bx[j - 1][1] < 1.5 * CM:
                floats.setdefault(cap, (i, bx[j - 1][0]))
            elif cap and cap[0] == "tab" and any(0 <= y - b[1] < 1.5 * CM for y in rl):
                floats.setdefault(cap, (i, b[0]))
            elif b[3] == "txt" and not LEADER.search(b[4]) and not re.match(r"\s*(注|Notes?\b)", b[4]):
                lines.append((i, b[0], b[4]))
    text, starts = "", []
    for ln in lines:
        starts.append(len(text))
        text += ln[2] + " "
    seen = {}
    for m in MENTION.finditer(text):
        k = np.searchsorted(starts, m.start(), side="right") - 1
        kind, nums = mentioned(m)
        for n in nums:
            seen.setdefault((kind, n), lines[k][:2])
    out = []
    for (kind, num), (pg, y) in sorted(floats.items(), key=lambda f: f[1]):
        if pg + 1 < first:
            continue
        name = ("figure " if kind == "fig" else "table ") + num
        at = seen.get((kind, num))
        if at is None:
            out.append(f"FAIL {name} (p{pg + 1}) is never mentioned in the text")
        elif at > (pg, y):
            out.append(f"FAIL {name} (p{pg + 1}) comes before its first mention in the text (p{at[0] + 1}): "
                       "move it after the paragraph that first mentions it")
        elif pg - at[0] >= 2:
            out.append(f"WARN {name} (p{pg + 1}) is {pg - at[0]} pages after its first mention (p{at[0] + 1}): "
                       "place it nearer, unless that mention is an overview of later figures")
    return out


def runs_over(page, bx, top):
    """The page opens with a table running over from the previous page: a table rule just above its first text
    line, below the running header (top), and no 续表 line."""
    t = next((b for b in bx if b[3] == "txt"), None)
    if t is None or CAPTION.match(t[4]) or CONTINUED.match(t[4]) or bx[0][3] == "img":
        return False
    return any(top + 4 < y <= t[0] + 1 and t[0] - y < CM for y in rules(page))


def keywords(body, left, body_size):
    """FAIL lines for keywords lines that are indented or not on their abstract's page."""
    out, head = [], None
    for i, bx in enumerate(body):
        for b in bx:
            if b[3] != "txt":
                continue
            if ABSTRACT_HEAD.match(b[4]) and (b[5] > body_size + 0.6 or b[6]):
                head = i
            elif KEYWORDS.match(b[4]):
                if b[2] - left > 3:
                    out.append(f"FAIL p{i + 1} keywords line indented {(b[2] - left) / CM:.1f} cm: start it at the "
                               "left margin")
                if head is not None and head != i:
                    out.append(f"FAIL p{i + 1} keywords on another page than the abstract heading (p{head + 1}): "
                               "shorten the abstract so that it and its keywords fit on one page")
                head = None
    return out


def check(pdf, gap_cm, first, emit_json=False):
    doc = pymupdf.open(pdf)
    pages = [boxes(p) for p in doc]
    is_furn = furniture(pages)
    body, tops = [], []
    for bx in pages:  # a header set as "title ⇥ chapter" gives two lines at one height: drop both
        head = [b for b in bx if is_furn(b) and not re.fullmatch(r"[ivxlcdmIVXLCDM\d\s\-–]+", b[4])]
        ys = {round(b[0]) for b in head}
        body.append([b for b in bx if not is_furn(b) and not (b[3] == "txt" and round(b[0]) in ys)])
        tops.append(max((b[1] for b in head if b[0] < 0.2 * doc[0].rect.height), default=0))
    chars = Counter()
    for bx in body:
        for b in bx:
            if b[3] == "txt":
                chars[round(b[5])] += len(b[4])
    body_size = chars.most_common(1)[0][0]
    text_bottom = max(max(b[1] for b in bx) for bx in body if bx)
    left = Counter(round(b[2]) for bx in body for b in bx if b[3] == "txt").most_common(1)[0][0]

    def heading(bx):  # the page opens with a chapter or section heading
        t = next((b for b in bx if b[3] == "txt"), None)
        return t is not None and not CAPTION.match(t[4]) and (t[5] > body_size + 0.6 or t[6])

    fails = warns = 0
    findings = []
    per_page = []
    if not emit_json:
        print(f"{pdf}: {len(doc)} pages, body text {body_size} pt, text block bottom {text_bottom / CM:.1f} cm")
    for i, bx in enumerate(body):
        if i + 1 < first or not bx:
            continue
        ink = ink_rows(doc[i], bx[0][0], text_bottom)
        gap = (text_bottom - (ink[-1] if len(ink) else max(b[1] for b in bx))) / CM
        txt = [b for b in bx if b[3] == "txt" and not CAPTION.match(b[4])]
        imgs = [b for b in bx if b[3] == "img"]
        prose = [b for b in txt if abs(b[5] - body_size) < 0.6]
        nxt = body[i + 1] if i + 1 < len(body) else []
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
        if i > 0 and runs_over(doc[i], bx, tops[i]):
            flags.append(f"FAIL a table runs over from p{i} without 续表 / \"Table n (continued)\" at its top: "
                         "build_docx.py adds it with LibreOffice; in LaTeX use longtable with \\conttab in \\endhead")
        if gap > gap_cm and nxt and not heading(nxt):
            cause = next((CAPTION.match(b[4])[0] for b in nxt[:3] if b[3] == "txt" and CAPTION.match(b[4])), "")
            cause = f": {cause} at the top of p{i + 2} did not fit here" if cause and (nxt[0][3] == "img" or
                                                                                       nxt[0][4].startswith(cause)) else ""
            flags.append(f"FAIL {gap:.1f} cm blank at the bottom, not a chapter or section end{cause}")
        def flow(b, below):  # body text, a float or caption, or (below a gap) a heading
            return b is not None and (b[3] == "img" or abs(b[5] - body_size) < 0.6 or bool(CAPTION.match(b[4]))
                                      or below and (b[5] > body_size or b[6]))
        for y0, y1 in pairwise(ink):
            above = next((b for b in reversed(bx) if b[1] <= y0 + 2), None)
            below = next((b for b in bx if b[0] >= y1 - 2), None)
            if (y1 - y0) / CM > gap_cm and not any(b[0] <= y0 and b[1] >= y1 for b in imgs) \
                    and flow(above, False) and flow(below, True):
                flags.append(f"FAIL {(y1 - y0) / CM:.1f} cm blank band at {y0 / CM:.1f}–{y1 / CM:.1f} cm")
        fails += sum(f.startswith("FAIL") for f in flags)
        warns += sum(f.startswith("WARN") for f in flags)
        for f in flags:
            lvl, _, msg = f.partition(" ")
            findings.append({"level": lvl, "page": i + 1, "message": msg})
        cap_list = [CAPTION.match(b[4])[0].replace(" ", "") for b in bx if b[3] == "txt" and CAPTION.match(b[4])]
        per_page.append({"page": i + 1, "gap_cm": round(gap, 2), "captions": cap_list, "flags": flags})
        if not emit_json:
            caps = " ".join(cap_list)
            print(f"p{i + 1:>3}  gap {gap:4.1f} cm  {caps:<24} {'; '.join(flags)}")
    for line in float_order(doc, body, first) + keywords(body, left, body_size):
        if not emit_json:
            print(line)
        lvl, _, msg = line.partition(" ")
        findings.append({"level": lvl, "page": None, "message": msg})
        fails += line.startswith("FAIL")
        warns += line.startswith("WARN")
    fonts = {(f[3].split("+")[-1], f[1]) for p in doc for f in p.get_fonts()}  # (name, file type)
    for name, ext in sorted(fonts):
        if ext == "n/a":
            msg = f"font {name} is not embedded"
            if not emit_json:
                print(f"WARN  {msg}")
            findings.append({"level": "WARN", "page": None, "message": msg})
            warns += 1
        elif any(name.replace(" ", "").startswith(fb.replace(" ", "")) for fb in FALLBACK):
            msg = f"fallback font {name}: install the font the document asks for, unless it is intended"
            if not emit_json:
                print(f"WARN  {msg}")
            findings.append({"level": "WARN", "page": None, "message": msg})
            warns += 1
    if emit_json:
        payload = {
            "file": Path(pdf).name,
            "pages": len(doc),
            "body_size_pt": body_size,
            "status": "fail" if fails else ("warn" if warns else "pass"),
            "fail_count": fails,
            "warn_count": warns,
            "findings": findings,
            "per_page": per_page,
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        print(f"{fails} FAIL, {warns} WARN")
    return fails


def previews(pdf, sheet, pages, out):
    doc = pymupdf.open(pdf)
    if pages:
        a, _, b = pages.partition("-")
        for k in range(int(a), min(int(b or a), len(doc)) + 1):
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
    ap.add_argument("--gap", type=float, default=3.0, help="largest blank space allowed (cm)")
    ap.add_argument("--first", type=int, default=1, help="first page to check (skip the cover and declaration)")
    ap.add_argument("--sheet", action="store_true")
    ap.add_argument("--pages", default="")
    ap.add_argument("--out", help="work folder for the rendered PDF and previews (default: system temp)")
    ap.add_argument("--pdf", help="also copy the PDF rendered from a .docx to this path")
    ap.add_argument("--json", action="store_true", help="output structured JSON report")
    a = ap.parse_args()
    f = Path(a.file).resolve()
    out = Path(a.out or Path(tempfile.gettempdir()) / "academic-report" / f.stem).resolve()
    out.mkdir(parents=True, exist_ok=True)
    pdf = to_pdf(f, out) if f.suffix.lower() == ".docx" else f
    if a.pdf and pdf != f:
        shutil.copyfile(pdf, a.pdf)
    fails = check(pdf, a.gap, a.first, emit_json=a.json)
    if a.sheet or a.pages:
        previews(pdf, a.sheet, a.pages, out)
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
