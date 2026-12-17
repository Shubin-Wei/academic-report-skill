#!/usr/bin/env python3
"""ppt_helpers.py — python-pptx building blocks for academic talks (16:9, white background).

Page anatomy (inches, 13.333 x 7.5), assertion-evidence layout, see references/design-and-figures.md.
Default "banner" header on blank decks:
  0.00-0.60  banner: section number and name (24 pt white), steps (19 pt) or logo on the right
  0.70-1.65  headline: one assertion vertically centred in its slot (22–28 pt bold)
  1.75-6.90  evidence: figures, table, flowchart or formula; text only for what the evidence does not show
             (TOP, BOTTOM)
  7.02       footer: citations "Author (Year)" (12 pt grey) and page number
Optional header_style="clean" (no banner, headline at 0.30, TOP 1.40); "minimal" is chosen automatically on
school templates.

Usage:
    import sys; sys.path.insert(0, "<skill-dir>/scripts")
    import ppt_helpers as H
    H.configure(accent="00552D", fig_dir="figures")
    prs = H.new_presentation()                       # or H.new_presentation("school_template.pptx")
    s = H.content_slide(prs, "一、研究背景", "一句话论断：本页的结论", "Zheng et al. (2022)", notes)
    fig = H.add_picture_fit(s, "fig01", 0.45, H.TOP, 7.9, 4.7, ha="l")
    H.add_mark(s, fig, 0.40, 0.30, 0.62, 0.55)        # box on the figure, in fractions of the figure
    prs.save("talk.pptx")
"""
import math
import os
import re

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

W, H = 13.333, 7.5
TOP, BOTTOM = 1.75, 6.9  # updated by configure() and new_presentation() for the header style
HEADLINE_PT = 28
EMU_IN = 914400

THEME = {
    "accent": "00552D",    # main colour: rule, subtitle, conclusion, table rules
    "accent2": "C55A11",   # second colour: key step, difficulty, marks on figures
    "pale": "EAF3EE",      # light tint: term blocks, table header
    "ink": "1F1F1F",       # body text
    "muted": "5F6B7A",     # footer, secondary text
    "latin": "Microsoft YaHei",  # English name: the Chinese name makes bold symbols fall back to another font
    "ea": "微软雅黑",
    "fig_dir": ".",
    "lang": "zh",          # "en" for English talks: Arial and English labels on the special pages
    "layout": None,        # content slide layout (name or index from inspect_template.py; None: Blank/空白/plainest)
    "blank_layout": None,  # cover/outline/section/question layout (None: Blank/空白/plainest, never content layout)
    "header_top": 0.22,    # top of the kicker in minimal mode (in); raise to clear a template's top banner
    "footer_y": 7.02,      # top of the footer (in); lower to clear a template's bottom bar (also updates BOTTOM)
    "header_style": None,  # None = auto ("banner" on blank decks, "minimal" on templates); or "banner"/"clean"/"minimal"
}
FONTS = {"zh": {"latin": "Microsoft YaHei", "ea": "微软雅黑"}, "en": {"latin": "Arial", "ea": "Arial"}}
_STATE = {"auto_header": "banner"}


def _header_style():
    return THEME["header_style"] or _STATE["auto_header"]


def _set_bounds():
    """TOP and BOTTOM of the evidence area for the current header style and template offsets."""
    global TOP, BOTTOM
    TOP = round(THEME["header_top"] + (1.18 if _header_style() == "clean" else 1.53), 2)
    BOTTOM = round(THEME["footer_y"] - 0.12, 2)

LABELS = {
    "zh": {"outline": "汇报提纲", "numerals": "一二三四五六", "end": "敬请批评指正",
           "backup": "备用", "refs": "参考文献", "backup_note": "备用页，不计入时长。", "conclusions": "结论"},
    "en": {"outline": "Outline", "numerals": "123456", "end": "Thank you — questions welcome",
           "backup": "Backup", "refs": "References", "backup_note": "Backup slide, not timed.",
           "conclusions": "Conclusions"},
}


def configure(**kw):
    """Override THEME entries, e.g. configure(accent="1C3D5A", fig_dir="figures").
    configure(lang="en") switches to an English talk: Arial for all text unless fonts are given; lang="zh" switches
    back to Microsoft YaHei. configure(layout=5, header_top=1.0, footer_y=6.84) adapts content slides to a school
    template's free band (also updates TOP and BOTTOM)."""
    unknown = set(kw) - set(THEME)
    if unknown:
        raise KeyError(f"unknown theme keys: {sorted(unknown)}")
    if "lang" in kw:
        kw = {**FONTS[kw["lang"]], **kw}
    THEME.update(kw)
    _set_bounds()


def label(key):
    return LABELS[THEME["lang"]][key]


def I(v):
    return Emu(int(round(v * EMU_IN)))


def rgb(hex_color):
    return RGBColor.from_string(hex_color)


def _blend(hex1, hex2, t):
    """Linearly blend two 6-digit hex colours (t=0 -> hex1, t=1 -> hex2)."""
    c1, c2 = [int(hex1[i:i + 2], 16) for i in (0, 2, 4)], [int(hex2[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join(f"{round(a + (b - a) * t):02X}" for a, b in zip(c1, c2))


# ---------------------------------------------------------------- deck and slides
_LAYOUT_PROMPT_RE = re.compile(r"(Title in here|Click to add|Lorem ipsum|单击此处添加|单击添加|点击此处添加|点击添加)", re.I)


def _strip_layout_prompts(prs):
    """Clear dummy prompt text (e.g. '单击添加您的标题') hidden inside non-placeholder group shapes of a template's
    layouts, while keeping decorative shapes, logos and banners intact."""

    def walk(shapes):
        for sh in shapes:
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                walk(sh.shapes)
            elif not getattr(sh, "is_placeholder", False) and sh.has_text_frame:
                if _LAYOUT_PROMPT_RE.search(sh.text_frame.text.strip()):
                    for p in sh.text_frame.paragraphs:
                        for r in p.runs:
                            r.text = ""

    for lo in prs.slide_layouts:
        walk(lo.shapes)


def new_presentation(template=None, clean_prompts=True):
    """Blank 16:9 deck, or a school/company template with its existing slides (and its slide sections, which would
    point at the removed slides and make PowerPoint ask to repair the file) removed. When clean_prompts=True,
    dummy prompt text inside non-placeholder layout groups (e.g. '单击添加您的标题') is cleared automatically.
    Run inspect_template.py first to see the template's layouts and where its decorations sit."""
    _SECTION["number"] = None
    _STATE["auto_header"] = "minimal" if template else "banner"
    _set_bounds()
    prs = Presentation(template) if template else Presentation()
    if template:
        sld_ids = prs.slides._sldIdLst
        for sld_id in list(sld_ids):
            prs.part.drop_rel(sld_id.rId)
            sld_ids.remove(sld_id)
        for sect in prs.part._element.findall(".//{http://schemas.microsoft.com/office/powerpoint/2010/main}sectionLst"):
            sect.getparent().remove(sect)
        if clean_prompts:
            _strip_layout_prompts(prs)
    else:
        prs.slide_width, prs.slide_height = I(W), I(H)
    return prs


_CONTENT_LAYOUT = object()


def _pick_layout(prs, spec):
    layouts = list(prs.slide_layouts)
    if isinstance(spec, int):
        if not 0 <= spec < len(layouts):
            raise IndexError(f"layout index {spec} out of range (0..{len(layouts) - 1})")
        return layouts[spec]
    if spec is not None:
        for lo in layouts:
            if lo.name == spec:
                return lo
        avail = ", ".join(f"[{i}] {lo.name!r}" for i, lo in enumerate(layouts))
        raise KeyError(f"layout {spec!r} not found; available: {avail}")
    for name in ("Blank", "空白"):
        for lo in layouts:
            if lo.name == name:
                return lo
    return min(layouts, key=lambda lo: (len(lo.placeholders), len(lo.shapes)))


def add_blank_slide(prs, layout=_CONTENT_LAYOUT):
    """Slide on `layout` (defaults to THEME["layout"]; special full-bleed pages pass THEME["blank_layout"]).
    Accepts a layout name or integer index from inspect_template.py; None picks Blank/空白 or the plainest layout.
    Placeholders are removed: every page element is placed by the helpers."""
    spec = THEME["layout"] if layout is _CONTENT_LAYOUT else layout
    s = prs.slides.add_slide(_pick_layout(prs, spec))
    for ph in list(s.placeholders):
        ph._element.getparent().remove(ph._element)
    return s


def set_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


# ---------------------------------------------------------------- text
def set_run_font(run, size, bold=False, color=None, italic=False):
    """Size, weight, colour; Latin text in THEME["latin"], East Asian text in THEME["ea"]."""
    f = run.font
    f.size, f.bold, f.italic, f.name = Pt(size), bold, italic, THEME["latin"]
    f.color.rgb = rgb(color or THEME["ink"])
    rpr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rpr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rpr, qn(tag))
        el.set("typeface", THEME["ea"])


_UNIT_RE = re.compile(r"(\d)[ \u2009](?=(°|[A-Za-zµΩ℃]{1,4}(?:[²³¹⁻⁰-⁹]+|\b)))")
_UNIT_CJK_RE = re.compile(r"(\d\u00a0(?:°C|°|[A-Za-zµΩ℃]{1,4}[²³¹⁻⁰-⁹]*)) (?=[\u4e00-\u9fff])")
_PERCENT_RE = re.compile(r"(?<=\d)[ \u2009](?=[%‰])")
_CJK_DIGIT_RE = re.compile(r"(?<=[\u4e00-\u9fff]) (?=[\d.]+)|(?<=\d) (?=[\u4e00-\u9fff])")
_WIDE_RE = re.compile(r"[\u2E80-\u9FFF\uF900-\uFAFF\uFF00-\uFFEF\u3000-\u303F]")


def keep_units(text):
    """Chinese number typesetting: no space between a number (or number+unit) and a Chinese character
    ("12个公园", "按0.3 °C阈值", as in Chinese journals) or before "%"; a no-break space between a number and a
    unit symbol ("350 m", "2.6 °C"), so a value never splits across lines."""
    text = _PERCENT_RE.sub("", _CJK_DIGIT_RE.sub("", text))
    text = _UNIT_RE.sub("\\1\u00a0", text)
    return _UNIT_CJK_RE.sub("\\1", text)


_NARROW_CHARS = frozenset(" iltrfjI1.,;:'()[]|/\\!-\u00a0")
_BROAD_CHARS = frozenset("MWmwABCDEFGHKNOPQRSTUVWXYZ@%×°")


def text_width(text, size):
    """Rough rendered width in inches: CJK/full-width 1.0 em, narrow Latin 0.35 em, broad Latin 0.72 em, else 0.57 em."""
    em = 0.0
    for ch in text:
        if _WIDE_RE.match(ch):
            em += 1.0
        elif ch in _NARROW_CHARS:
            em += 0.35
        elif ch in _BROAD_CHARS:
            em += 0.72
        else:
            em += 0.57
    return em * size / 72


def split_two_lines(text, size, width):
    """Break a two-line headline cleanly: prefer punctuation cuts where both halves fit (avoiding tiny stubs),
    else break at a space near the middle so English headlines never leave a 1-2 word orphan on line 2."""
    lim = width * 0.96  # slight safety margin so borderline lines do not self-wrap
    if text_width(text, size) <= lim:
        return [text]
    cuts = [m.end() for m in re.finditer(r"[，,；;：:]\s*|\s—\s", text)]
    fits = [c for c in cuts if max(text_width(text[:c], size), text_width(text[c:], size)) <= lim]
    def balance(c):
        left = text_width(text[:c].rstrip(), size)
        right = text_width(text[c:].lstrip(), size)
        return abs(left - right)
    if fits:
        k = min(fits, key=balance)
        if balance(k) <= 0.45 * lim:
            return [text[:k].rstrip(), text[k:].strip()]
    # Fallback for space-separated (e.g. English) headlines without punctuation: break at a balanced space
    spaces = [m.start() for m in re.finditer(r" ", text)]
    sp_fits = [c for c in spaces if max(text_width(text[:c], size), text_width(text[c + 1:], size)) <= lim]
    # Chinese clauses often have no spaces. Keep the connective at the start of the next line.
    clauses = [m.start() for m in re.finditer(r"但|而|因此|同时|从而|并且|相比之下", text)]
    clause_fits = [c for c in clauses if c and max(text_width(text[:c], size),
                                                  text_width(text[c:], size)) <= lim]
    if sp_fits or fits or clause_fits:
        k = min(sp_fits + fits + clause_fits, key=balance)
        return [text[:k].rstrip(), text[k:].strip()]
    return [text]


def fit_headline(headline, width, size=HEADLINE_PT, min_size=22):
    """Fit a headline cleanly: if shrinking down to `min_size` lets it sit on one crisp line (avoiding awkward
    stubs), prefer the single line; otherwise use two balanced lines at min(size, 24) pt so line 2 stays well
    clear of TOP."""
    if not isinstance(headline, str):
        return headline, size
    headline = keep_units(headline)
    lim = width * 0.96
    for s in range(size, min_size - 1, -1):
        if text_width(headline, s) <= lim:
            return [headline], s
    two_sz = min(size, 24)
    return split_two_lines(headline, two_sz, width), two_sz


# Native PowerPoint non-round bullet presets: (glyph, buSzPct) — chosen for Microsoft YaHei & Arial coverage (no fallback)
_BULLET_SPECS = {
    "square": ("■", 58000),
    "diamond": ("◆", 72000),
    "arrow": ("»", 90000),
    "hollow": ("□", 58000),
}
_EMPH_RE = re.compile(r"\*\*([^\s*](?:[^*]*?[^\s*])?)\*\*|==([^\s=](?:[^=]*?[^\s=])?)==")


def _resolve_color(col, default):
    if col is None:
        return default
    if isinstance(col, str) and col in THEME:
        return THEME[col]
    return str(col).lstrip("#")


def _is_rich_runs(obj):
    return isinstance(obj, list) and bool(obj) and all(
        isinstance(r, tuple) and len(r) == 2 and isinstance(r[1], dict) for r in obj
    )


def _plain_text(obj):
    if _is_rich_runs(obj):
        return "".join(str(t) for t, _ in obj)
    return _EMPH_RE.sub(lambda m: m.group(1) or m.group(2), str(obj))


def highlight_runs(text, keywords=None, color=None, accent2=None, base_color=None, parse_markup=True):
    """Turn a string into styled runs with bold + colour keyword highlights.
    Supports two lightweight inline markers (when parse_markup=True):
      **keyword**  -> bold + primary highlight colour (default THEME['accent'])
      ==keyword==  -> bold + secondary accent colour (default THEME['accent2'])
    And/or explicit `keywords`: list of strings (highlighted in `color`/THEME['accent']) or
    dict {keyword: hex_or_theme_key} (e.g. {'50 m': 'accent2', '1999年': 'accent'}).
    Already-built rich run lists [(text, style_dict), ...] are returned unchanged."""
    if _is_rich_runs(text):
        return text
    s = str(text)
    c1 = _resolve_color(color, THEME["accent"])
    c2 = _resolve_color(accent2, THEME["accent2"])
    base_st = {"color": base_color} if base_color else {}
    runs = []
    if parse_markup and ("**" in s or "==" in s):
        pos = 0
        for m in _EMPH_RE.finditer(s):
            if m.start() > pos:
                runs.append((s[pos:m.start()], dict(base_st)))
            if m.group(1) is not None:
                runs.append((m.group(1), {"bold": True, "color": c1}))
            else:
                runs.append((m.group(2), {"bold": True, "color": c2}))
            pos = m.end()
        if pos < len(s):
            runs.append((s[pos:], dict(base_st)))
    else:
        runs = [(s, dict(base_st))]

    if keywords:
        if isinstance(keywords, dict):
            kw_map = {str(k): _resolve_color(v, c1) for k, v in keywords.items() if k}
        else:
            kw_map = {str(k): c1 for k in keywords if k}
        if kw_map:
            pat = re.compile("|".join(re.escape(k) for k in sorted(kw_map, key=len, reverse=True)))
            out = []
            for seg, st in runs:
                if st.get("bold"):
                    out.append((seg, st))
                    continue
                pos = 0
                for m in pat.finditer(seg):
                    if m.start() > pos:
                        out.append((seg[pos:m.start()], dict(st)))
                    out.append((m.group(0), {"bold": True, "color": kw_map[m.group(0)]}))
                    pos = m.end()
                if pos < len(seg):
                    out.append((seg[pos:], dict(st)))
            runs = out
    return runs or [(s, dict(base_st))]


def add_textbox(slide, x, y, w, h, paras, size=24, bold=False, color=None, align="l", anchor="t",
                spacing=1.25, bullets=False, after=0, wrap=True, bullet_color=None,
                highlights=None, hi_color=None, parse_markup=True):
    """paras: list of str, or of [(text, {size, bold, color, italic, sub, sup})] for mixed runs in one paragraph.
    Inline keyword highlights: **keyword** (bold + THEME['accent'] or hi_color), ==keyword== (bold + THEME['accent2']),
    or pass highlights=['kw1', ...] / {'kw1': 'accent2'}. Numbers keep their units on the same line.
    bullets: False (default), True (native PowerPoint '■' square bullet in THEME['accent'], never round '•'),
    or 'square'/'diamond'/'arrow'/'hollow' (or a custom single glyph)."""
    tb = slide.shapes.add_textbox(I(x), I(y), I(w), I(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
    if isinstance(paras, str) or _is_rich_runs(paras):
        paras = [paras]
    bchar, bsz = None, 75000
    if bullets:
        key = "square" if bullets is True else bullets
        if key in _BULLET_SPECS:
            bchar, bsz = _BULLET_SPECS[key]
            if key == "diamond" and THEME["lang"] == "en":
                bchar, bsz = _BULLET_SPECS["square"]  # Arial lacks ◆; stay fallback-free
        else:
            bchar, bsz = str(bullets), 75000
    bcol = bullet_color or THEME["accent"]
    for k, para in enumerate(paras):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
        p.line_spacing = spacing
        is_last = (k == len(paras) - 1)
        if after and not (is_last and anchor == "m"):
            p.space_after = Pt(after)
        if bchar:
            if not after and not (is_last and anchor == "m"):
                p.space_after = Pt(size * 0.65)
            ppr = p._p.get_or_add_pPr()
            ppr.set("marL", str(int(0.28 * EMU_IN)))
            ppr.set("indent", str(-int(0.28 * EMU_IN)))
            bu_clr = etree.SubElement(ppr, qn("a:buClr"))
            etree.SubElement(bu_clr, qn("a:srgbClr")).set("val", bcol)
            etree.SubElement(ppr, qn("a:buSzPct")).set("val", str(bsz))
            etree.SubElement(ppr, qn("a:buFont")).set("typeface", THEME["latin"])  # else LibreOffice uses OpenSymbol
            etree.SubElement(ppr, qn("a:buChar")).set("char", bchar)
        runs = highlight_runs(para, keywords=highlights, color=hi_color, base_color=color,
                              parse_markup=parse_markup) if isinstance(para, str) else para
        for text, st in runs:
            r = p.add_run()
            r.text = keep_units(text)
            set_run_font(r, st.get("size", size), st.get("bold", bold), st.get("color", color), st.get("italic", False))
            if st.get("sub") or st.get("sup"):
                r._r.get_or_add_rPr().set("baseline", "-25000" if st.get("sub") else "30000")
    return tb


def add_items(slide, x, y, w, h, items, style="square", size=20, anchor="m", spacing=1.25,
              gap=0.22, label_w=None, color=None, accent_color=None,
              highlights=None, hi_color=None, parse_markup=True):
    """Structured list with PowerPoint-native non-round bullets or clean hanging columns (never round '•' dots).
    items: list of str, rich run lists, or (label, body) tuples.
    Keyword highlighting works in all styles via inline **primary** (bold + accent/hi_color) and ==secondary==
    (bold + THEME['accent2']) markup, or via `highlights=['kw', ...]` / `{'kw': 'accent2'}`.
    style:
      'square'  — native PowerPoint '■' bullet in accent colour, single editable textbox with hanging indent (default)
      'diamond' — native PowerPoint '◆' bullet in accent colour (falls back to '■' in English/Arial)
      'arrow'   — native PowerPoint '»' chevron bullet in accent colour
      'hollow'  — native PowerPoint '□' hollow square bullet in accent colour
      'num'     — fixed left accent numerals ('01', '02', ...) + hanging-aligned body column
      'stack'   — two-tier: accent bold short title on line 1, clean dark body directly below
      'kv'      — two-column key–value alignment (fixed left key column, left-aligned right value)
    anchor='m' vertically centres the whole list inside (y .. y+h) so short lists never leave bottom dead space."""
    if not items:
        return []
    ac = accent_color or THEME["accent"]
    ic = color or THEME["ink"]
    hc = _resolve_color(hi_color, ac)
    if style in _BULLET_SPECS:
        paras = []
        for it in items:
            if not _is_rich_runs(it) and isinstance(it, (tuple, list)) and len(it) == 2:
                body_runs = highlight_runs(it[1], keywords=highlights, color=hc, base_color=ic,
                                           parse_markup=parse_markup)
                paras.append([(f"{it[0]}：", {"bold": True, "color": ac})] + body_runs)
            else:
                paras.append(highlight_runs(it, keywords=highlights, color=hc, base_color=ic,
                                            parse_markup=parse_markup))
        tb = add_textbox(slide, x, y, w, h, paras, size=size, color=ic, anchor=anchor, spacing=spacing,
                         bullets=style, after=max(10, int(round(gap * 72))), bullet_color=ac,
                         parse_markup=False)
        return [tb]
    # Normalize items to (head, body) pairs
    norm = []
    for idx, it in enumerate(items, 1):
        if not _is_rich_runs(it) and isinstance(it, (tuple, list)) and len(it) == 2:
            norm.append((str(it[0]), it[1]))
        else:
            if style == "num":
                norm.append((f"{idx:02d}", it))
            elif style in ("dash", "square", "arrow"):
                norm.append(({"dash": "—", "square": "▪", "arrow": "▸"}[style], it))
            else:
                norm.append(("", it))

    def _est_lines(txt, sz, col_w):
        avail = max(col_w - 0.05, 0.5)
        plain = _plain_text(txt)
        return sum(max(1, math.ceil(text_width(keep_units(seg), sz) / avail)) for seg in plain.split("\n"))

    if style == "stack":
        head_sz = max(16, size - 2)
        item_hs = []
        for head, body in norm:
            hh = (head_sz * 1.25 / 72) if head else 0.0
            bh = _est_lines(body, size, w) * size * 1.25 * spacing / 72
            item_hs.append((hh, bh, hh + bh + (0.04 if head else 0.0)))
        total_h = sum(t[2] for t in item_hs) + gap * (len(norm) - 1)
        cur_y = y + (max(0.0, h - total_h) / 2 if anchor == "m" else (max(0.0, h - total_h) if anchor == "b" else 0.0))
        shapes = []
        for (head, body), (hh, bh, th) in zip(norm, item_hs):
            if head:
                shapes.append(add_textbox(slide, x, cur_y, w, hh + 0.06, head, size=head_sz, bold=True,
                                          color=ac, anchor="t", spacing=1.0))
            shapes.append(add_textbox(slide, x, cur_y + hh + (0.04 if head else 0.0), w, bh + 0.08, body,
                                      size=size, color=ic, anchor="t", spacing=spacing,
                                      highlights=highlights, hi_color=hc, parse_markup=parse_markup))
            cur_y += th + gap
        return shapes

    # Hanging-column styles: num / dash / square / arrow / kv
    if label_w is None:
        if style == "num":
            lw = 0.52
        elif style in ("dash", "square", "arrow"):
            lw = 0.34
        else:  # kv
            lw = min(w * 0.38, max(1.15, max(text_width(keep_units(hd), size) for hd, _ in norm) + 0.28))
    else:
        lw = label_w
    col_gap = 0.14 if style != "kv" else 0.22
    bw = max(0.8, w - lw - col_gap)
    item_hs = [max(size * 1.35 / 72, _est_lines(body, size, bw) * size * 1.25 * spacing / 72) for _, body in norm]
    total_h = sum(item_hs) + gap * (len(norm) - 1)
    cur_y = y + (max(0.0, h - total_h) / 2 if anchor == "m" else (max(0.0, h - total_h) if anchor == "b" else 0.0))
    shapes = []
    for (head, body), ih in zip(norm, item_hs):
        h_sz = size if style != "num" else max(size, 20)
        head_w = text_width(keep_units(head), h_sz)
        while style == "kv" and h_sz > 15 and head_w > lw:
            h_sz -= 1
            head_w = text_width(keep_units(head), h_sz)
        wrap_head = style == "kv" and head_w > lw
        shapes.append(add_textbox(slide, x, cur_y, lw, ih + 0.06, head, size=h_sz, bold=True, color=ac,
                                  align="l", anchor="t", spacing=1.0, wrap=wrap_head))
        shapes.append(add_textbox(slide, x + lw + col_gap, cur_y, bw, ih + 0.08, body, size=size, color=ic,
                                  align="l", anchor="t", spacing=spacing,
                                  highlights=highlights, hi_color=hc, parse_markup=parse_markup))
        cur_y += ih + gap
    return shapes


# ---------------------------------------------------------------- shapes
def add_box(slide, x, y, w, h, fill=None, line=None, line_pt=1.25, shape=MSO_SHAPE.RECTANGLE, radius=None, alpha=None):
    """Flat shape without shadow. fill=None leaves it unfilled; line=None leaves it without outline."""
    s = slide.shapes.add_shape(shape, I(x), I(y), I(w), I(h))
    if fill:
        s.fill.solid()
        s.fill.fore_color.rgb = rgb(fill)
    else:
        s.fill.background()
    if line:
        s.line.color.rgb = rgb(line)
        s.line.width = Pt(line_pt)
    else:
        s.line.fill.background()
    _drop_style(s)
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = 0.15 if radius is None else radius
    if alpha is not None and fill:
        clr = s._element.spPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
        etree.SubElement(clr, qn("a:alpha")).set("val", str(int(alpha * 100000)))
    return s


def shape_text(shape, text, size, color="FFFFFF", bold=True, align="c", fit=False):
    """Text inside a shape, centred vertically; text may be a list of lines. fit=True keeps a single line by
    lowering the size until it fits the shape's width."""
    tf = shape.text_frame
    tf.margin_left = tf.margin_right = Emu(int(0.06 * EMU_IN))
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.word_wrap = not fit
    if fit:
        avail = shape.width / EMU_IN - 0.2
        longest = max(text if isinstance(text, list) else [text], key=len)
        while size > 12 and text_width(longest, size) * (1.08 if bold else 1.0) > avail:
            size -= 1
    for k, ln in enumerate(text if isinstance(text, list) else [text]):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER}[align]
        r = p.add_run()
        r.text = keep_units(ln)
        set_run_font(r, size, bold, color)


def _drop_style(shape):
    """Remove the theme style reference python-pptx gives new shapes: LibreOffice draws its theme shadow even when
    the shadow is switched off, so fill and line are set explicitly and nothing is inherited."""
    style = shape._element.find(qn("p:style"))
    if style is not None:
        shape._element.remove(style)


def add_line(slide, x0, y0, x1, y1, color=None, width=1.5):
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, I(x0), I(y0), I(x1), I(y1))
    c.line.color.rgb = rgb(color or THEME["muted"])
    c.line.width = Pt(width)
    _drop_style(c)
    return c


def add_arrow(slide, x0, y0, x1, y1, color=None, width=2.5):
    c = add_line(slide, x0, y0, x1, y1, color or THEME["accent"], width)
    etree.SubElement(c.line._get_or_add_ln(), qn("a:tailEnd")).set("type", "triangle")
    return c


def add_term(slide, x, y, w, head, text, head_w=2.2, h=1.05, size=24, color=None):
    """Term block: the term on a light tint on the left, its explanation (str or list) on the right.
    Fine for a few pages; do not make it the layout of every page. Keep explanations short (a phrase, a number,
    an arrow) and let their lengths differ: rows of "label: one 30-character sentence" read as AI-made."""
    tag = add_box(slide, x, y, head_w, h, THEME["pale"], shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.12)
    shape_text(tag, head, 22, color=color or THEME["accent"], fit=True)
    add_textbox(slide, x + head_w + 0.2, y, w - head_w - 0.2, h, text, size=size, anchor="m", spacing=1.1)


# ---------------------------------------------------------------- page template
def _kicker(slide, kicker, section=None):
    """Section label above the headline. 'clean' shows none: the headline carries the page. 'banner' is a compact
    0.60 in full-width accent band with white text; 'minimal' (school templates) a small accent chip and coloured
    text on white."""
    style = _header_style()
    if style == "clean":
        return
    x = 0.50
    if style == "banner":
        add_box(slide, 0, 0, W, 0.60, THEME["accent"])
        text = f"{section}. {kicker}" if section else kicker
        kw = min(6.0, max(2.6, text_width(text, 24) + 0.45))
        add_textbox(slide, x, 0, kw, 0.60, text, size=24, bold=True, color="FFFFFF", anchor="m", spacing=1.0)
        return
    y = THEME["header_top"]
    if section:
        chip = add_box(slide, x, y, 0.44, 0.38, THEME["accent"], shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.18)
        shape_text(chip, str(section), 16)
        x += 0.58
    add_textbox(slide, x, y, 6.4, 0.38, kicker, size=16, bold=True, color=THEME["accent"], anchor="m")


def add_header(slide, kicker, headline=None, logo=None, section=None):
    """Section label (none, banner or chip, by header style) and the headline (assertion on white, auto-fitted to
    avoid awkward orphan wraps)."""
    style = _header_style()
    banner = style == "banner"
    y0 = 0.24 if banner else THEME["header_top"]
    _kicker(slide, kicker, section)
    logo_w = 0.0
    if logo:
        with Image.open(logo) as im:
            ratio = im.size[0] / im.size[1]
        hh = 0.42 if banner else 0.45
        ly = 0.09 if banner else max(0.10, y0 - 0.07)
        logo_w = hh * ratio
        slide.shapes.add_picture(logo, I(W - 0.40 - logo_w), I(ly), I(logo_w), I(hh))
    if headline:
        # In 'clean' the logo shares the headline row, so the headline gives it room.
        width = W - 1.0 - (logo_w + 0.3 if style == "clean" and logo else 0)
        lines, hsz = fit_headline(headline, width, HEADLINE_PT)
        # Centre the text itself, so fitting a long headline never pulls it towards the banner.
        top = {"banner": 0.70, "clean": y0 + 0.08}.get(style, y0 + 0.48)
        sp = 1.08 if isinstance(lines, list) and len(lines) > 1 else 1.0
        add_textbox(slide, 0.50, top, width, 0.95, lines, size=hsz, bold=True, anchor="m", spacing=sp)


def add_stepbar(slide, steps, k, x0=7.6, right_pad=None):
    """Progressive sub-steps within the current section, flush right at the top: steps = short names, k = current
    (0-based). 'banner': white text on the band; 'clean': small grey text above the headline, the current step in
    the accent colour; 'minimal': chips from x0. A top-right logo and the stepbar are mutually exclusive: keep the
    logo on the cover. A locked template logo is avoided automatically; pass right_pad to reserve custom width."""
    style = _header_style()
    if style == "minimal":
        x1 = W - (0.40 if right_pad is None else right_pad)
        gap = 0.05
        y0, bh = THEME["header_top"], 0.38
        bw = (x1 - x0 - gap * (len(steps) - 1)) / len(steps)
        for i, name in enumerate(steps):
            on = i == k
            b = add_box(slide, x0 + i * (bw + gap), y0, bw, bh, THEME["accent"] if on else "EEF1EF",
                        shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.2)
            shape_text(b, f"{i + 1} {name}", 15, color="FFFFFF" if on else THEME["muted"], bold=on, fit=True)
        return
    banner = style == "banner"
    right_edge = W - (0.50 if right_pad is None else right_pad)
    has_logo = right_pad is not None and right_pad > 0.50
    if right_pad is None:
        for sh in list(slide.shapes) + list(slide.slide_layout.shapes):
            try:
                is_pic = sh.shape_type == MSO_SHAPE_TYPE.PICTURE
            except Exception:
                is_pic = False
            if is_pic and sh.top is not None and sh.left is not None:
                if (sh.top / EMU_IN) < 0.85 and (sh.left / EMU_IN) > W * 0.60:
                    right_edge = min(right_edge, sh.left / EMU_IN - 0.30)
                    has_logo = True
    if banner:  # leave room for the section name on the band ('1. 章名' when a right logo is also present)
        left_clear = 4.00 if has_logo else 6.50
        for sh in slide.shapes:
            if sh.has_text_frame and sh.top is not None and (sh.top / EMU_IN) < 0.55 and (sh.left or 0) / EMU_IN < 1.5:
                kt = sh.text_frame.text.strip()
                if kt:
                    left_clear = max(3.20, 0.50 + text_width(kt, 24) + 0.55)
                    break
        sz0, y, h = 19, 0.05, 0.46
        on_col, dim_col = "FFFFFF", _blend(THEME["accent"], "FFFFFF", 0.60)
        sep_col = _blend(THEME["accent"], "FFFFFF", 0.74)
    else:
        left_clear = W * 0.45
        sz0, y, h = 14, 0.03, 0.27
        on_col, dim_col = THEME["accent"], THEME["muted"]
        sep_col = _blend(THEME["muted"], "FFFFFF", 0.45)
    sz, sep_w = sz0, 0.34 * sz0 / 19
    max_w = max(2.2, right_edge - left_clear)
    while sz > sz0 - 6:
        widths = [text_width(st, sz) + 0.14 for st in steps]
        if sum(widths) + sep_w * (len(steps) - 1) <= max_w:
            break
        sz -= 1
    else:
        widths = [text_width(st, sz) + 0.14 for st in steps]
    x = right_edge - (sum(widths) + sep_w * (len(steps) - 1))
    for i, name in enumerate(steps):
        on = i == k
        w = widths[i]
        add_textbox(slide, x, y, w, h, name, size=sz, bold=on, color=on_col if on else dim_col,
                    align="c", anchor="m", spacing=1.0, wrap=False)
        if on:
            add_box(slide, x + 0.06, y + h - 0.01, w - 0.12, 0.03 if banner else 0.02, on_col)
        x += w
        if i < len(steps) - 1:
            add_textbox(slide, x, y - 0.02, sep_w, h, "›", size=sz + 5, bold=False, color=sep_col,
                        align="c", anchor="m", spacing=1.0, wrap=False)
            x += sep_w


def add_footer(slide, cite, number):
    """cite: "Zheng et al. (2022)；王悦等 (2022)" — author and year only."""
    fy = THEME["footer_y"]
    style = _header_style()
    if style == "banner":
        add_box(slide, 0, H - 0.06, W, 0.06, THEME["accent"])
    if cite:
        add_textbox(slide, 0.50, fy, 10.8, 0.32, cite, size=12, color=THEME["muted"], anchor="m", spacing=1.0)
    clean = style == "clean"
    add_textbox(slide, 11.83, fy, 1.0, 0.32, str(number), size=12, bold=not clean,
                color=THEME["muted"] if clean else THEME["accent"], align="r", anchor="m", spacing=1.0)


_SECTION = {"number": None}  # set by set_section or section_slide, shown on the kicker chip of the pages that follow


def set_section(number):
    """Start part `number` of the talk without a divider page: the following content pages show it on their
    kicker chip. Short talks (15 min or less) use this instead of section_slide."""
    _SECTION["number"] = number


def content_slide(prs, kicker, headline, cite, notes, logo=None, section=None):
    """Kicker and assertion headline, footer with citations and page number, speaker notes.
    section defaults to the number of the last section_slide."""
    s = add_blank_slide(prs)
    add_header(s, kicker, headline, logo, _SECTION["number"] if section is None else section)
    add_footer(s, cite, len(prs.slides))
    set_notes(s, notes)
    return s


def add_cover_scrim(slide, x, y, w, h, color="FFFFFF", opacity=0.82):
    """Semi-transparent layer over a cover photo so the title stays readable."""
    return add_box(slide, x, y, w, h, color, alpha=opacity)


def save(prs, path, track_hash=False):
    """Save the deck to `path` (creating parent directories if needed).
    By default (`track_hash=False`), writes only the .pptx file with no sidecar .sha256 file.
    When `track_hash=True` (or a `<path>.sha256` already exists), records the file hash and saves as
    `<name>_v2.pptx` (or `_v3` ...) if the existing file was hand-edited in PowerPoint."""
    import hashlib

    def digest(f):
        with open(f, "rb") as fp:
            return hashlib.sha256(fp.read()).hexdigest()

    parent = os.path.dirname(os.path.abspath(path))
    if parent:
        os.makedirs(parent, exist_ok=True)
    stamp = path + ".sha256"
    if not track_hash and not os.path.exists(stamp):
        prs.save(path)
        return path
    saved_hash = None
    if os.path.exists(stamp):
        with open(stamp, encoding="utf-8") as fp:
            saved_hash = fp.read().strip()
    if os.path.exists(path) and saved_hash != digest(path):
        root, ext = os.path.splitext(path)
        k = 2
        while os.path.exists(f"{root}_v{k}{ext}"):
            k += 1
        print(f"{path} was edited after the last build; kept it, saving this build as {root}_v{k}{ext}")
        path, stamp = f"{root}_v{k}{ext}", f"{root}_v{k}{ext}.sha256"
    prs.save(path)
    with open(stamp, "w", encoding="utf-8") as f:
        f.write(digest(path) + "\n")
    return path


# ---------------------------------------------------------------- figures and marks on them
def _image_path(name):
    return os.fspath(name) if os.path.exists(name) else os.path.join(THEME["fig_dir"], os.fspath(name) + ".png")


def _region_size(region, iw, ih):
    left, top, right, bottom = region
    if not (0 <= left < right <= 1 and 0 <= top < bottom <= 1):
        raise ValueError("Crop must have 0 <= left < right <= 1 and 0 <= top < bottom <= 1")
    return (right - left) * iw, (bottom - top) * ih


def add_picture_fit(slide, name, x, y, w, h, ha="c", va="t", *, crop=None):
    """Fit a picture into an inch box. Optional crop=(left, top, right, bottom) in original image fractions.
    The native PowerPoint crop keeps the source image. Returns the visible (x, y, w, h) for fig_point/add_mark."""
    path = _image_path(name)
    with Image.open(path) as im:
        iw, ih = im.size if crop is None else _region_size(crop, *im.size)
    a = iw / ih
    ww, hh = (w, w / a) if w / a <= h else (h * a, h)
    xx = x + {"l": 0, "c": (w - ww) / 2, "r": w - ww}[ha]
    yy = y + {"t": 0, "m": (h - hh) / 2, "b": h - hh}[va]
    pic = slide.shapes.add_picture(path, I(xx), I(yy), I(ww), I(hh))
    if crop is not None:
        left, top, right, bottom = crop
        pic.crop_left, pic.crop_top = left, top
        pic.crop_right, pic.crop_bottom = 1 - right, 1 - bottom
    return xx, yy, ww, hh


def add_detail_pair(slide, name, regions, x, y, w, h, gap=0.35):
    """Two editable crops of one image, side by side at the same inches per source pixel.
    Regions use add_picture_fit fractions. Returns two visible boxes. Verify uniform physical scale
    in the source, keep a locator/legend on the slide, and add labels outside the data."""
    if len(regions) != 2 or not (w > gap >= 0 and h > 0):
        raise ValueError("Expected two regions, w > gap >= 0 and h > 0")
    path = _image_path(name)
    with Image.open(path) as im:
        sizes = [_region_size(region, *im.size) for region in regions]
    scale = min((w - gap) / sum(iw for iw, _ in sizes), h / max(ih for _, ih in sizes))
    left = x + (w - gap - sum(iw * scale for iw, _ in sizes)) / 2
    boxes = []
    for region, (iw, ih) in zip(regions, sizes):
        width = iw * scale
        boxes.append(add_picture_fit(slide, path, left, y, width, ih * scale, crop=region))
        left += width + gap
    return tuple(boxes)


def add_picture_fill(slide, path, x, y, w, h):
    """Picture filling the box, cropped (not stretched) to its aspect ratio; for cover photos."""
    with Image.open(path) as im:
        a = im.size[0] / im.size[1]
    pic = slide.shapes.add_picture(path, I(x), I(y), I(w), I(h))
    excess = 1 - (w / h) / a if a > w / h else 1 - a / (w / h)
    if a > w / h:
        pic.crop_left = pic.crop_right = excess / 2
    else:
        pic.crop_top = pic.crop_bottom = excess / 2
    return pic


def add_spotlight(slide, fig, fx0, fy0, fx1, fy1, opacity=0.72):
    """Dim a placed figure except one region (fractions of the figure), for a figure explained part by part:
    put the same figure on two or three pages and move the spotlight. Pair it with add_mark if the region
    needs an outline."""
    x0, y0 = fig_point(fig, fx0, fy0)
    x1, y1 = fig_point(fig, fx1, fy1)
    fx, fy, fw, fh = fig
    for bx, by, bw, bh in ((fx, fy, fw, y0 - fy), (fx, y1, fw, fy + fh - y1),
                           (fx, y0, x0 - fx, y1 - y0), (x1, y0, fx + fw - x1, y1 - y0)):
        if bw > 0.01 and bh > 0.01:
            add_box(slide, bx, by, bw, bh, "FFFFFF", alpha=opacity)


def add_dim(slide, fig, fx0, fy0, fx1, fy1, opacity=0.72):
    """Dim only one region of a placed figure (fractions of the figure), leaving axes, labels and legends outside
    the region untouched."""
    x0, y0 = fig_point(fig, fx0, fy0)
    x1, y1 = fig_point(fig, fx1, fy1)
    if x1 - x0 > 0.01 and y1 - y0 > 0.01:
        add_box(slide, x0, y0, x1 - x0, y1 - y0, "FFFFFF", alpha=opacity)


def add_figure_row(slide, names, x, y, w, h, gap=0.35, titles=None, captions=None, title_size=18, cap_size=20,
                   letters=None):
    """Two to four figures side by side at one common height, without paper-style (a)/(b) panel letters by default.
    Use `titles` for short meaningful labels directly above each figure (e.g. periods, sites, models) and/or
    `captions` below each figure (str, or a list of runs for sub- and superscripts).
    Returns the placed figure boxes for add_mark / fig_point."""
    paths = [n if os.path.exists(n) else os.path.join(THEME["fig_dir"], n + ".png") for n in names]
    ratios = []
    for pth in paths:
        with Image.open(pth) as im:
            ratios.append(im.size[0] / im.size[1])
    title_h = 0.42 if titles else 0
    cap_h = 0.5 if captions else 0
    fh = min(h - title_h - cap_h, (w - gap * (len(paths) - 1)) / sum(ratios))
    xx = x + (w - fh * sum(ratios) - gap * (len(paths) - 1)) / 2
    fy = y + title_h
    figs = []
    for k, (pth, a) in enumerate(zip(paths, ratios)):
        fw = fh * a
        if titles and titles[k]:
            add_textbox(slide, xx, y, fw, title_h - 0.04, titles[k], size=title_size, bold=False,
                        color=THEME["ink"], align="c", anchor="b", spacing=1.0)
        slide.shapes.add_picture(pth, I(xx), I(fy), I(fw), I(fh))
        if letters:
            add_textbox(slide, xx, fy, 0.6, 0.4, f"({letters[k]})", size=20, bold=True, anchor="t", spacing=1.0)
        if captions and captions[k]:
            cap = captions[k] if isinstance(captions[k], str) else [captions[k]]  # str or a list of runs
            add_textbox(slide, xx, fy + fh + 0.08, fw, cap_h, cap, size=cap_size, align="c", spacing=1.0)
        figs.append((xx, fy, fw, fh))
        xx += fw + gap
    return figs


def add_flow(slide, steps, x, y, w, box_h=0.8, details=None, on=None, size=22, detail_size=20):
    """Flowchart of a method left to right: one rounded box per step joined by arrows, with what goes in or what
    the step does (data, numbers, parameters) under each box. details: one str or list of lines per step;
    on: index of a step in the accent fill (the one the page is about)."""
    n, arrow = len(steps), 0.45
    bw = (w - arrow * (n - 1)) / n
    for k, name in enumerate(steps):
        bx = x + k * (bw + arrow)
        hot = k == on
        b = add_box(slide, bx, y, bw, box_h, THEME["accent"] if hot else THEME["pale"],
                    line=None if hot else THEME["accent"], line_pt=1.25, shape=MSO_SHAPE.ROUNDED_RECTANGLE,
                    radius=0.15)
        shape_text(b, name, size, color="FFFFFF" if hot else THEME["accent"], fit=True)
        if k < n - 1:
            add_arrow(slide, bx + bw + 0.07, y + box_h / 2, bx + bw + arrow - 0.07, y + box_h / 2)
        if details and details[k]:
            add_textbox(slide, bx, y + box_h + 0.18, bw, 1.4, details[k], size=detail_size, align="c", spacing=1.15)


def add_figure_source(slide, fig, text, size=12):
    """Citation right under a placed figure, for pages whose figures come from different sources."""
    x, y, w, h = fig
    add_textbox(slide, x, y + h + 0.04, w, 0.34, text, size=size, color=THEME["muted"], anchor="t", spacing=1.0)


def fig_point(fig, fx, fy):
    """Slide position (in) of a point given as fractions of a placed figure."""
    return fig[0] + fx * fig[2], fig[1] + fy * fig[3]


def add_mark(slide, fig, fx0, fy0, fx1, fy1, color=None, width=3.0, oval=False, halo=3.0):
    """Box or ring over the evidence: white halo under a thick coloured line, visible on busy originals.
    Keep it off the figure's own text; use width=2.5, halo=1.5 where gaps are tight."""
    x0, y0 = fig_point(fig, fx0, fy0)
    x1, y1 = fig_point(fig, fx1, fy1)
    shape = MSO_SHAPE.OVAL if oval else MSO_SHAPE.RECTANGLE
    add_box(slide, x0, y0, x1 - x0, y1 - y0, line="FFFFFF", line_pt=width + halo, shape=shape)
    return add_box(slide, x0, y0, x1 - x0, y1 - y0, line=color or THEME["accent2"], line_pt=width, shape=shape)


def add_leader(slide, x0, y0, x1, y1, color=None, width=2.25, arrowhead=False):
    """Leader from beside a label (x0, y0) to a feature (x1, y1), ending in a dot or an arrowhead."""
    color = color or THEME["accent2"]
    add_line(slide, x0, y0, x1, y1, "FFFFFF", width + 3)
    (add_arrow if arrowhead else add_line)(slide, x0, y0, x1, y1, color, width)
    if not arrowhead:
        d = 0.11
        add_box(slide, x1 - d / 2, y1 - d / 2, d, d, color, line="FFFFFF", line_pt=1, shape=MSO_SHAPE.OVAL)


def add_callout(slide, x, y, w, h, paras, color=None, size=20):
    """Label on a figure: white box with a thin coloured frame and coloured bold text, so it covers little of
    the original. Wrapping is off because PowerPoint and LibreOffice wrap differently; give each line its own
    paragraph and leave width to spare."""
    color = color or THEME["accent2"]
    add_box(slide, x, y, w, h, "FFFFFF", line=color, line_pt=1.5)
    return add_textbox(slide, x + 0.06, y, w - 0.12, h, paras, size=size, bold=True, color=color,
                       align="c", anchor="m", spacing=1.0, wrap=False)


# ---------------------------------------------------------------- tables and formulas
def _cell_borders(cell, widths_pt, color):
    """Write lnL, lnR, lnT, lnB at the start of tcPr: the schema puts them before the fill,
    and PowerPoint ignores borders written after <a:solidFill>."""
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)
    for i, (tag, wpt) in enumerate(zip(("lnL", "lnR", "lnT", "lnB"), widths_pt)):
        ln = etree.Element(qn(f"a:{tag}"), w=str(int(wpt * 12700)))
        if wpt > 0:
            etree.SubElement(etree.SubElement(ln, qn("a:solidFill")), qn("a:srgbClr")).set("val", color)
        else:
            etree.SubElement(ln, qn("a:noFill"))
        tcPr.insert(i, ln)


def add_three_line_table(slide, data, x, y, w, h, col_widths=None, size=20, header_fill=None,
                         highlight_rows=(), bold_cells=()):
    """Academic three-line table: thick top and bottom rules, thin rule under the header, no vertical lines.
    data[0] is the header row. First column left-aligned, the others centred.
    highlight_rows: data row indices (header = 0) on a light tint, e.g. the method the talk proposes;
    bold_cells: (row, col) pairs in bold, e.g. the best value in each column."""
    rows, cols = len(data), len(data[0])
    shape = slide.shapes.add_table(rows, cols, I(x), I(y), I(w), I(h))
    tbl = shape.table
    tbl.first_row = tbl.horz_banding = False
    style = tbl._tbl.tblPr.find(qn("a:tableStyleId"))
    if style is not None:
        tbl._tbl.tblPr.remove(style)
    if col_widths:
        for ci, cw in enumerate(col_widths):
            tbl.columns[ci].width = I(cw)
    color = THEME["accent"]
    for ri, row in enumerate(data):
        for ci, val in enumerate(row):
            cell = tbl.cell(ri, ci)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            tint = ri == 0 or ri in highlight_rows
            cell.fill.fore_color.rgb = rgb((header_fill or THEME["pale"]) if tint else "FFFFFF")
            top = 1.5 if ri == 0 else 0
            bottom = 0.75 if ri == 0 else (1.5 if ri == rows - 1 else 0)
            _cell_borders(cell, (0, 0, top, bottom), color)
            tf = cell.text_frame
            for li, line in enumerate(str(val).split("\n")):
                p = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
                p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
                r = p.add_run()
                r.text = keep_units(line)
                set_run_font(r, size + (1 if ri == 0 else 0), bold=(ri == 0 or (ri, ci) in bold_cells))
    return shape


def render_formula_png(tex, out_path, fontsize=28, dpi=300, color="#1F1F1F"):
    """Formula as a transparent PNG via matplotlib mathtext in STIX (serif, like LaTeX), e.g.
    r"$\\Delta T_\\mathrm{max}$": variables italic, text subscripts and operators upright (\\mathrm, \\exp).
    Place it with add_formula so that fontsize is its real size on the slide, the same on every page."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    with plt.rc_context({"mathtext.fontset": "stix", "font.family": "STIXGeneral"}):  # LaTeX-like serif maths
        fig = plt.figure(figsize=(0.01, 0.01))
        fig.text(0, 0, tex, fontsize=fontsize, color=color)
        fig.savefig(out_path, dpi=dpi, transparent=True, bbox_inches="tight", pad_inches=0.04)
    plt.close(fig)
    return out_path


def add_formula(slide, png, x, y, w=None, dpi=300):
    """Formula image at its natural size (pixels / dpi), so every formula in the deck has the size it was rendered
    at. Given w, it is centred in a box of that width starting at x."""
    with Image.open(png) as im:
        pw, ph = im.size[0] / dpi, im.size[1] / dpi
    xx = x + (w - pw) / 2 if w else x
    slide.shapes.add_picture(png, I(xx), I(y), I(pw), I(ph))
    return xx, y, pw, ph


def configure_matplotlib(font="Microsoft YaHei"):
    """Plain academic style for figures drawn for slides (size the figure to its width on the slide)."""
    import matplotlib.pyplot as plt
    plt.rcParams.update({
        "font.sans-serif": [font, "Noto Sans CJK SC", "Arial", "DejaVu Sans"],
        "axes.unicode_minus": False,
        "axes.spines.top": False,
        "axes.spines.right": False,
        "font.size": 12,
        "savefig.dpi": 300,
    })


# ---------------------------------------------------------------- special pages
def title_slide(prs, title_lines, presenter, affiliation, date=None, venue=None, photo=None, logo=None, notes=""):
    """Top half in the accent colour (over a photo if given, at 80 % opacity) with the white title;
    presenter, affiliation and date below. Small-group talks: presenter="小组成员：甲　乙"."""
    s = add_blank_slide(prs, layout=THEME["blank_layout"])
    if photo:
        add_picture_fill(s, photo, 0, 0, W, 3.9)
    add_box(s, 0, 0, W, 3.9, THEME["accent"], alpha=0.80 if photo else None)
    if venue:
        add_textbox(s, 0.5, 0.25, 9.0, 0.5, venue, size=20, bold=True, color="FFFFFF", anchor="m")
    if logo:
        with Image.open(logo) as im:
            r = im.size[0] / im.size[1]
        s.shapes.add_picture(logo, I(W - 0.4 - 0.6 * r), I(0.2), I(0.6 * r), I(0.6))
    # Keep manual line breaks. Allow a formal long title to fit without a third orphan line.
    cover_size = 44
    lines = [title_lines] if isinstance(title_lines, str) else title_lines
    if lines and all(isinstance(line, str) for line in lines):
        while cover_size > 36 and any(text_width(keep_units(line), cover_size) > (W - 1.2) * 0.96 for line in lines):
            cover_size -= 1
    add_textbox(s, 0.6, 0.9, W - 1.2, 2.6, title_lines, size=cover_size, bold=True, color="FFFFFF", align="c",
                anchor="m", spacing=1.12)
    add_textbox(s, 0.5, 4.45, W - 1.0, 0.6, presenter, size=26, bold=True, color="3F3F3F", align="c", anchor="m")
    add_textbox(s, 0.5, 5.2, W - 1.0, 0.55, affiliation, size=22, color="3F3F3F", align="c", anchor="m")
    if date:
        add_textbox(s, 0.5, 5.85, W - 1.0, 0.5, date, size=20, color=THEME["muted"], align="c", anchor="m")
    set_notes(s, notes)
    return s


def outline_slide(prs, parts, notes="", heading=None, numerals=None):
    """Accent panel on the left with the heading; on the right one line per part, its number and its name.
    No line of small text under the names: what each part answers is said, not shown."""
    heading, numerals = heading or label("outline"), numerals or label("numerals")
    s = add_blank_slide(prs, layout=THEME["blank_layout"])
    add_box(s, 0, 0, 4.3, H, THEME["accent"])
    add_textbox(s, 0.3, 3.05, 3.7, 1.2, heading, size=40, bold=True, color="FFFFFF", align="c", anchor="m",
                spacing=1.0)
    n = len(parts)
    dy = min(1.3, 5.6 / n)
    y0 = (H - dy * n) / 2
    for k, name in enumerate(parts):
        y = y0 + dy * k
        add_textbox(s, 5.0, y, 1.0, dy, numerals[k], size=40, bold=True, color=THEME["accent"], anchor="m",
                    spacing=1.0)
        add_textbox(s, 6.1, y, 6.8, dy, name, size=32, bold=True, anchor="m", spacing=1.0)
    set_notes(s, notes)
    return s


def section_slide(prs, number, name, notes=""):
    """Divider before a part of a long talk (20 min or more, defences), on the accent colour: the number and the
    name, nothing under them. Following content pages show the number on their kicker chip. Short talks use
    set_section instead: a divider every few pages is the look of generated decks."""
    set_section(number)
    s = add_blank_slide(prs, layout=THEME["blank_layout"])
    add_box(s, 0, 0, W, H, THEME["accent"])
    add_textbox(s, 1.0, 2.2, 2.2, 2.1, str(number), size=100, bold=True, color="FFFFFF", anchor="m", spacing=1.0)
    add_textbox(s, 3.3, 2.2, 9.2, 2.1, name, size=48, bold=True, color="FFFFFF", anchor="m", spacing=1.1)
    set_notes(s, notes)
    return s


def end_slide(prs, text=None, notes=""):
    """Optional closing page echoing the title page: the accent band with the closing line. The conclusion slide
    is usually the better last page."""
    text = text or label("end")
    s = add_blank_slide(prs, layout=THEME["blank_layout"])
    add_box(s, 0, 0, W, 4.6, THEME["accent"])
    add_textbox(s, 0.6, 1.4, W - 1.2, 2.0, text, size=54, bold=True, color="FFFFFF", align="c", anchor="m")
    set_notes(s, notes)
    return s


def conclusion_slide(prs, points, headline, figure=None, cite=None, kicker=None, notes="",
                     highlights=None, hi_color=None):
    """Last slide of the talk, left on screen during questions.
    headline: the one sentence the audience should take home (the talk's message, not the word "结论").
    points: 2–4 numbered lines (str with optional **primary**/==accent2== keyword highlights, or rich runs) that
    answer the opening question with their key numbers and end with what the result means or what comes next.
    figure: the key result figure, on the right, so the page is recognisable during questions.
    Thanks and the invitation to ask are said in the script, not set in large type at the bottom."""
    s = content_slide(prs, kicker or label("conclusions"), headline, cite, notes, section="")
    size = 24 if figure else 28
    text_w = 5.9 if figure else W - 1.9
    n = len(points)
    dy = min(1.35, (BOTTOM - TOP - 0.2) / n)
    y0 = TOP + (BOTTOM - TOP - dy * n) / 2
    for k, pt in enumerate(points):
        y = y0 + dy * k
        add_textbox(s, 0.5, y, 0.6, dy, str(k + 1), size=size, bold=True, color=THEME["accent"], anchor="m",
                    spacing=1.0)
        if isinstance(pt, str):
            has_markup = ("**" in pt or "==" in pt)
            lines = [pt] if has_markup else split_two_lines(keep_units(pt), size, text_w)
        else:
            lines = [pt]
        add_textbox(s, 1.1, y, text_w, dy, lines, size=size, anchor="m", spacing=1.12,
                    highlights=highlights, hi_color=hi_color)
    if figure:
        fx = 1.1 + text_w + 0.4
        add_picture_fit(s, figure, fx, TOP, W - 0.5 - fx, BOTTOM - TOP, ha="r", va="m")
    return s


def question_slide(prs, question, kicker=None, notes=""):
    """A page that is only the question the next part answers, on a light tint: a pause before a key result."""
    s = add_blank_slide(prs, layout=THEME["blank_layout"])
    add_box(s, 0, 0, W, H, THEME["pale"])
    if kicker:
        _kicker(s, kicker, _SECTION["number"])
    if isinstance(question, str):
        question = split_two_lines(question, 44, W - 2.6)  # break at the comma, never leave "？" alone
    add_textbox(s, 1.2, 2.3, W - 2.4, 2.4, question, size=44, bold=True, color=THEME["accent"], align="c",
                anchor="m", spacing=1.25)
    add_footer(s, None, len(prs.slides))
    set_notes(s, notes)
    return s


def hide_slide(slide):
    """Skip this slide in the normal PowerPoint slideshow."""
    slide._element.set("show", "0")


def ref_slide(prs, refs, size=16, kicker=None, headline=None, *, hidden=True):
    """Build a reference slide, hidden in the slideshow by default."""
    s = content_slide(prs, kicker or label("backup"), headline or label("refs"), None, label("backup_note"), section="")
    add_textbox(s, 0.6, TOP, W - 1.2, BOTTOM - TOP, refs, size=size, spacing=1.15, after=8)
    if hidden:
        hide_slide(s)
    return s
