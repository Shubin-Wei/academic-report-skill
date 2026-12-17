#!/usr/bin/env python3
"""slide_text.py — read-only inspector for .pptx / .potx decks.

    python3 slide_text.py deck.pptx               # Markdown per slide (titles, text, tables, charts, notes)
    python3 slide_text.py deck.pptx --headlines   # Ghost Deck / title chain (one line per slide)
    python3 slide_text.py deck.pptx --json        # structured JSON output

Extracts content top-to-bottom without modifying the deck. Hidden slides and notes starting with
"备用" / "Backup" are marked as backup slides.
"""
import argparse
import json
import re
import sys
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from export_notes import _banner_bottom, headline, read_notes

EMU_IN = 914400


def _one_line(text):
    return " ".join(str(text or "").split())


def _position(shape):
    try:
        return (shape.top or 0, shape.left or 0)
    except Exception:
        return (0, 0)


def _iter_sorted_shapes(shapes):
    items = []
    for sh in shapes:
        items.append(sh)
    return sorted(items, key=_position)


def _kicker(slide, sw_in):
    banner_end = _banner_bottom(slide, sw_in)
    if not banner_end:
        return ""
    parts = []
    for sh in _iter_sorted_shapes(slide.shapes):
        if not sh.has_text_frame:
            continue
        top_in = (sh.top or 0) / EMU_IN
        if top_in < banner_end - 0.05:
            txt = _one_line(sh.text_frame.text)
            if txt:
                parts.append(txt)
    return " | ".join(parts)


def _extract_chart(shape):
    chart = shape.chart
    title = ""
    try:
        if chart.has_title and chart.chart_title.has_text_frame:
            title = _one_line(chart.chart_title.text_frame.text)
        categories = [_one_line(c.label) for c in chart.plots[0].categories]
        series = [(_one_line(s.name), list(s.values)) for s in chart.series]
    except Exception as exc:
        return {"title": title, "error": f"{type(exc).__name__}: {exc}", "rows": []}
    rows = [["Category", *(name for name, _ in series)]]
    for idx, cat in enumerate(categories):
        rows.append([cat, *(str(vals[idx]) if idx < len(vals) else "" for _, vals in series)])
    return {"title": title, "error": None, "rows": rows}


def _extract_shape(shape, texts, tables, charts, pictures):
    try:
        stype = shape.shape_type
    except Exception:
        stype = None
    if stype == MSO_SHAPE_TYPE.GROUP:
        for child in _iter_sorted_shapes(shape.shapes):
            _extract_shape(child, texts, tables, charts, pictures)
        return
    if stype == MSO_SHAPE_TYPE.PICTURE or shape._element.tag.endswith("}pic"):
        try:
            alt = _one_line(shape._element._nvXxPr.cNvPr.get("descr", ""))
        except Exception:
            alt = ""
        pictures.append({"name": shape.name or "", "alt": alt})
        return
    if getattr(shape, "has_table", False):
        rows = [[_one_line(cell.text) for cell in row.cells] for row in shape.table.rows]
        if rows:
            tables.append(rows)
        return
    if getattr(shape, "has_chart", False):
        charts.append(_extract_chart(shape))
        return
    if shape.has_text_frame:
        raw = shape.text_frame.text.replace("\v", "\n").strip()
        if raw:
            texts.append(raw)


def _md_table(rows):
    if not rows:
        return []
    out = ["| " + " | ".join(c.replace("|", "\\|") for c in rows[0]) + " |"]
    out.append("|" + " --- |" * len(rows[0]))
    for r in rows[1:]:
        out.append("| " + " | ".join(c.replace("|", "\\|") for c in r) + " |")
    return out


def extract_deck(path):
    prs = Presentation(str(path))
    sw_in = (prs.slide_width or int(13.333 * EMU_IN)) / EMU_IN
    slides = []
    for idx, slide in enumerate(prs.slides, 1):
        notes, backup = read_notes(slide)
        head = headline(slide, sw_in)
        kick = _kicker(slide, sw_in)
        texts, tables, charts, pictures = [], [], [], []
        for sh in _iter_sorted_shapes(slide.shapes):
            _extract_shape(sh, texts, tables, charts, pictures)
        slides.append({
            "number": idx,
            "backup": backup,
            "kicker": kick,
            "headline": head,
            "texts": texts,
            "tables": tables,
            "charts": charts,
            "pictures": pictures,
            "notes": notes.strip(),
        })
    return slides


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx", type=Path, help="path to .pptx or .potx file")
    mode = ap.add_mutually_exclusive_group()
    mode.add_argument("--headlines", action="store_true", help="print Ghost Deck title chain (one line per slide)")
    mode.add_argument("--json", action="store_true", help="output structured JSON")
    args = ap.parse_args()

    if not args.pptx.is_file():
        print(f"File not found: {args.pptx}", file=sys.stderr)
        return 2

    slides = extract_deck(args.pptx)
    if args.json:
        print(json.dumps({"file": args.pptx.name, "slides": slides}, ensure_ascii=False, indent=2))
        return 0

    if args.headlines:
        for s in slides:
            tag = " [Backup]" if s["backup"] else ""
            title = s["headline"] or (s["texts"][0].splitlines()[0] if s["texts"] else "(no title)")
            kick = f"{s['kicker']} | " if s["kicker"] and s["kicker"] != title else ""
            print(f"#{s['number']:02d}{tag} {kick}{title}")
        return 0

    blocks = []
    for s in slides:
        tag = " (Backup)" if s["backup"] else ""
        lines = [f"<!-- Slide {s['number']}{tag} -->"]
        if s["kicker"]:
            lines.append(f"**{s['kicker']}**")
        if s["headline"]:
            lines.append(f"# {s['headline']}")
        for txt in s["texts"]:
            if _one_line(txt) in (s["kicker"], s["headline"]):
                continue
            lines.append(txt)
        for tbl in s["tables"]:
            lines.extend(["", *_md_table(tbl), ""])
        for ch in s["charts"]:
            heading = f"### Chart{': ' + ch['title'] if ch['title'] else ''}"
            lines.append(heading)
            if ch["error"]:
                lines.append(f"[chart data not readable ({ch['error']})]")
            elif ch["rows"]:
                lines.extend(["", *_md_table(ch["rows"]), ""])
        for pic in s["pictures"]:
            lines.append(f"![{pic['alt']}]({pic['name']})")
        if s["notes"]:
            lines.extend(["", f"> Notes: {s['notes']}"])
        blocks.append("\n".join(lines))
    print("\n\n---\n\n".join(blocks))
    return 0


if __name__ == "__main__":
    sys.exit(main())
