#!/usr/bin/env python3
"""inspect_template.py — what a school or company template offers before building on it.

    python inspect_template.py template.pptx

Lists every slide layout with its placeholders, backgrounds (<p:bg>) and the decorations it draws (logos, bands,
pictures, from the layout and its master), in inches, the band free of decorations, and a suggested
ppt_helpers.configure(layout=..., header_top=..., footer_y=...) call when a layout carries top or bottom bands.
"""
import argparse
import re

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

EMU_IN = 914400.0
P_NS = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
PROMPT_RE = re.compile(r"(Title in here|Click to add|Lorem ipsum|单击此处添加|单击添加|点击此处添加|点击添加)", re.I)


def find_layout_prompts(shapes):
    found = []
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            found.extend(find_layout_prompts(sh.shapes))
        elif not getattr(sh, "is_placeholder", False) and sh.has_text_frame:
            txt = sh.text_frame.text.strip()
            if txt and PROMPT_RE.search(txt):
                found.append(txt)
    return found


def bg_kind(el):
    bg = el.find(f".//{P_NS}bg")
    if bg is None:
        return None
    if bg.find(f".//{A_NS}blipFill") is not None:
        return "image"
    if bg.find(f".//{A_NS}gradFill") is not None:
        return "gradient"
    if bg.find(f".//{A_NS}solidFill") is not None:
        return "solid"
    return "background"


def boxes(shapes):
    out = []
    for sh in shapes:
        if sh.is_placeholder or sh.width is None:
            continue
        x, y, w, h = [(v or 0) / EMU_IN for v in (sh.left, sh.top, sh.width, sh.height)]
        out.append((sh.shape_type and str(sh.shape_type).split(".")[-1].split(" ")[0].lower(), x, y, w, h))
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("template")
    a = ap.parse_args()
    prs = Presentation(a.template)
    sw, sh = prs.slide_width / EMU_IN, prs.slide_height / EMU_IN
    print(f"canvas {sw:.2f} x {sh:.2f} in, {len(prs.slides)} sample slides, {len(prs.slide_layouts)} layouts\n")
    any_deco = False
    for k, lo in enumerate(prs.slide_layouts):
        deco = boxes(lo.shapes) + boxes(lo.slide_master.shapes)
        deco = [d for d in deco if not (d[3] > sw * 0.95 and d[4] > sh * 0.95)]  # full-page backgrounds aside
        used = len([s for s in prs.slides if s.slide_layout == lo])
        bg = bg_kind(lo._element)
        if deco or bg == "image":
            any_deco = True
        print(f"[{k}] {lo.name!r}: {len(lo.placeholders)} placeholders, used by {used} sample slides"
              + (f", layout bg={bg}" if bg else ""))
        for ph in lo.placeholders:
            print(f"      placeholder {ph.placeholder_format.type!s:<22} y {ph.top / EMU_IN:.2f}-"
                  f"{(ph.top + ph.height) / EMU_IN:.2f}  x {ph.left / EMU_IN:.2f}-{(ph.left + ph.width) / EMU_IN:.2f}")
        for kind, x, y, w, h in deco:
            print(f"      decoration  {kind:<22} y {y:.2f}-{y + h:.2f}  x {x:.2f}-{x + w:.2f}")
        for pt in find_layout_prompts(lo.shapes):
            print(f"      ⚠ prompt text in layout group: {pt!r} (auto-cleared by new_presentation)")
        top = max([y + h for _, x, y, w, h in deco if y < sh * 0.25] or [0.0])
        bottom = min([y for _, x, y, w, h in deco if y > sh * 0.75] or [sh])
        print(f"      free band: y {top:.2f}-{bottom:.2f} in")
        if deco and top <= 1.5 and bottom >= 6.4:
            ht = max(0.22, round(top + 0.08, 2))
            fy = min(7.02, round(bottom - 0.36, 2))
            if ht > 0.22 or fy < 7.02:
                print(f"      suggested: H.configure(layout={k}, header_top={ht:.2f}, footer_y={fy:.2f})")
        print()
    if not any_deco and prs.slides:
        print("note: no decorations found on layouts or master; if the sample slides look styled, the decorations "
              "live on the sample slides themselves and will be removed by new_presentation().")


if __name__ == "__main__":
    main()
