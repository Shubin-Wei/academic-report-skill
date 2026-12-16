#!/usr/bin/env python3
"""build_docx.py: build a Word report from report.md + report.toml.

    python build_docx.py report.toml            # writes the docx named in report.toml

report.md is plain Markdown with a few additions (full syntax in references/word.md):

    # 绪论                         numbered chapter;  "# 摘要 {-}" unnumbered;  "# 目录 {toc}" table of contents
    ## 研究背景                    section 1.1;  ### 1.1.1
    ![图名（Smith et al., 2020）](figures/fig01.png){#fig:map width=0.8}
    Table: 表名 {#tab:par}         followed by a pipe table; ":---:" in the rule row centres a column;
                                   a second pipe table after a blank line is the next block of the same table
    正文[^1]  /  [^1]: 注释内容      footnote mark and footnote text
    $$ T = 2\\pi\\sqrt{L/g} $$ {#eq:period}
    @fig:map  @tab:par  @eq:period  cross-references;  **bold** *italic* ^sup^ ~sub~ $inline$ `code`
    注：...                         a note paragraph right after a figure or table
    \\newpage                       page break

Headings named 参考文献 / References switch to the reference-list style. Equations go through
pandoc (pandoc on PATH, or `pip install pypandoc_binary`) and become native Word equations. A table that runs
over a page break is split there (pages from LibreOffice): the next page opens with 续表 / "(continued)", the
header row repeated and no caption.
"""
import copy
import json
import re
import shutil
import sys
import tempfile
try:
    import tomllib
except ModuleNotFoundError:  # Python < 3.11 fallback
    try:
        import tomli as tomllib
    except ModuleNotFoundError:
        sys.exit("build_docx.py requires Python 3.11+ (stdlib tomllib) or `pip install tomli`.")
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph

import lo_export
from docx_ooxml import add_footnotes, border, cjk_punct_fonts, field, finish, omml, set_fonts
from report_md import FNREF, INLINE, REF_HEADINGS, XREF, number, parse

DEFAULTS = {
    "lang": "zh", "kind": "report", "title": "", "md": "report.md", "output": "report.docx",
    "page": {"margins_cm": [2.5, 2.5, 3.0, 2.5], "line_spacing": 1.5, "chapter_new_page": True,
             "header": "title-chapter", "header_text": "", "numbering": "chapter",
             "chapter_format": "{n}　{title}", "toc_depth": 2, "front_numbering": "lowerRoman",
             "heading_numbers": "arabic", "footnote_numbers": "decimal", "continued_tables": True},
    "fonts": {"cjk": "宋体", "cjk_heading": "黑体", "latin": "Times New Roman", "mono": "Consolas",
              "body": 12, "h1": 16, "h2": 14, "h3": 12, "caption": 10.5, "header": 10.5,
              "references": 10.5, "footnote": 9, "cover_title": 22},
    "citation": {"superscript_numeric": True},
    # per-level overrides: font (CJK), bold, align (center | left), indent (characters), space (lines before/after)
    "headings": {"h1": {}, "h2": {}, "h3": {}},
}
HEADING_SPACE_PT = {1: (24, 18), 2: (24, 6), 3: (12, 6)}
# journal manuscripts: double spacing, one running figure count, no running header, no page per section
KIND_DEFAULTS = {"manuscript": {"line_spacing": 2.0, "numbering": "global", "header": "none",
                                "chapter_new_page": False}}
# "gap" sits between label and number: none in Chinese, where Word spaces CJK and digits itself
LABELS = {"zh": {"fig": "图", "tab": "表", "eq": "式", "gap": "", "sep": "　", "toc": "目录"},
          "en": {"fig": "Fig.", "tab": "Table", "eq": "Eq.", "gap": " ", "sep": ". ", "toc": "Contents"}}
HAN = re.compile(r"[\u4e00-\u9fff]")
NUMCITE = re.compile(r"\[\d+(?:[,，\-–]\s?\d+)*\]")
KEYWORDS = re.compile(r"^\**\s*(关键词|关键字|Key\s*words)\s*[：:]", re.I)
FNMARK = re.compile("\ue000([^\ue001]+)\ue001")  # a footnote mark while the paragraph is set
ZH_NUM = "零一二三四五六七八九"


def zh_num(n):
    """1 → 一, 10 → 十, 23 → 二十三 (chapter and section numbers up to 99)."""
    tens, ones = divmod(n, 10)
    return (("" if tens == 1 else ZH_NUM[tens]) + "十" if tens else "") + (ZH_NUM[ones] if ones or not tens else "")


def continued(label, lang):
    """续表2.1 / Table 2 (continued): the line that opens a table's next page."""
    return f"续{label}" if lang == "zh" else f"{label} (continued)"


def table_mark(doc, text, new_page):
    """A right-aligned caption-size line at the end of the document: 续表2.1, （接下页）."""
    p = doc.add_paragraph(style="Note")
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pf = p.paragraph_format
    pf.space_before, pf.space_after = Pt(0), Pt(3)
    pf.page_break_before = pf.keep_with_next = new_page
    p.add_run(text)
    return p


def merge(base, over):
    out = dict(base)
    for k, v in over.items():
        out[k] = merge(base[k], v) if isinstance(v, dict) and isinstance(base.get(k), dict) else v
    return out


# ---------------------------------------------------------------- the builder
class Builder:
    def __init__(self, cfg, root):
        self.cfg, self.root = cfg, root
        self.f, self.pg, self.lang = cfg["fonts"], cfg["page"], cfg["lang"]
        self.L = LABELS[self.lang]
        tpl = cfg.get("template")
        self.doc = Document(str(root / tpl)) if tpl else Document()
        self.math = iter(())
        self.in_refs = False
        self.after_float = False
        s = self.doc.sections[0]
        if tpl:  # a school template: keep its styles and page setup, drop its sample text
            body = self.doc.element.body
            for el in list(body):
                if el.tag != qn("w:sectPr"):
                    body.remove(el)
        else:
            self.setup_styles()
            s.page_width, s.page_height = Cm(21.0), Cm(29.7)
            t, b, l, r = self.pg["margins_cm"]
            s.top_margin, s.bottom_margin, s.left_margin, s.right_margin = Cm(t), Cm(b), Cm(l), Cm(r)
            s.header_distance, s.footer_distance = Cm(1.5), Cm(1.5)
        self.custom_styles()
        self.text_width = s.page_width - s.left_margin - s.right_margin

    # ---- styles
    def setup_styles(self):
        f, st = self.f, self.doc.styles
        ls = self.pg["line_spacing"]
        normal = st["Normal"]
        set_fonts(normal.element, f["latin"], f["cjk"], f["body"], False)
        pf = normal.paragraph_format
        if isinstance(ls, str):
            pf.line_spacing_rule, pf.line_spacing = WD_LINE_SPACING.EXACTLY, Pt(float(ls.rstrip("pt")))
        else:
            pf.line_spacing = ls
        pf.space_before = pf.space_after = Pt(0)
        pf.first_line_indent = Pt(2 * f["body"]) if self.lang == "zh" else Cm(0.75)
        pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf.widow_control = True
        for lvl, (before, after) in HEADING_SPACE_PT.items():
            h, o = st[f"Heading {lvl}"], self.cfg["headings"][f"h{lvl}"]
            set_fonts(h.element, f["latin"], o.get("font", f["cjk_heading"]), f[f"h{lvl}"],
                      o.get("bold", self.lang == "en"))
            h.font.color.rgb = None
            h.font.italic = False
            rpr = h.element.get_or_add_rPr()
            for tag in ("w:color", "w:i"):
                for e in rpr.findall(qn(tag)):
                    rpr.remove(e)
            hp = h.paragraph_format
            hp.space_before, hp.space_after = Pt(before), Pt(after)
            hp.first_line_indent = Pt(o.get("indent", 0) * f["body"])
            hp.line_spacing, hp.keep_with_next = 1.0, True
            align = o.get("align", "center" if lvl == 1 and self.lang == "zh" else "left")
            hp.alignment = WD_ALIGN_PARAGRAPH.CENTER if align == "center" else WD_ALIGN_PARAGRAPH.LEFT
            if "space" in o:  # "段前段后 0.5 行": Word reads beforeLines, LibreOffice the point values
                hp.space_before = hp.space_after = Pt(o["space"] * f["body"])
                sp = h.element.get_or_add_pPr().find(qn("w:spacing"))
                sp.set(qn("w:beforeLines"), str(round(o["space"] * 100)))
                sp.set(qn("w:afterLines"), str(round(o["space"] * 100)))
        cap = st["Caption"]
        set_fonts(cap.element, f["latin"], f["cjk"], f["caption"], False)
        cap.font.color.rgb = None
        cap.font.italic = False
        for e in cap.element.get_or_add_rPr().findall(qn("w:color")):
            e.getparent().remove(e)
        cp = cap.paragraph_format
        cp.alignment, cp.first_line_indent, cp.line_spacing = WD_ALIGN_PARAGRAPH.CENTER, Pt(0), 1.15
        cp.space_before, cp.space_after = Pt(3), Pt(9)
        for lvl in (1, 2, 3):
            s = st.add_style(f"toc {lvl}", WD_STYLE_TYPE.PARAGRAPH)
            s.base_style = normal
            set_fonts(s.element, f["latin"], f.get("toc1", f["cjk_heading"]) if lvl == 1 else f["cjk"], f["body"])
            s.paragraph_format.first_line_indent = Pt(0)
            s.paragraph_format.left_indent = Pt(2 * f["body"] * (lvl - 1))
        for name in ("Header", "Footer"):
            set_fonts(st[name].element, f["latin"], f["cjk"], f["header"])
            ppr = st[name].element.get_or_add_pPr()
            for tabs in ppr.findall(qn("w:tabs")):
                ppr.remove(tabs)
            st[name].paragraph_format.first_line_indent = Pt(0)
            st[name].paragraph_format.line_spacing = 1.0

    def custom_styles(self):
        """Styles Word lacks (reference list, notes, code, figure paragraphs, TOC title); a template's own win."""
        f, st = self.f, self.doc.styles
        left, centre = WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER
        r = f["references"]
        spec = {  # name: (latin, cjk, size, paragraph format)
            "Reference": (f["latin"], f["cjk"], r, dict(left_indent=Pt(2 * r), first_line_indent=Pt(-2 * r),
                                                       line_spacing=1.25, alignment=left)),  # left: long DOIs
            "Note": (f["latin"], f["cjk"], f["caption"], dict(line_spacing=1.15, space_after=Pt(9))),
            "Code": (f["mono"], f["cjk"], 9, dict(line_spacing=1.0, alignment=left)),
            "Figure": (f["latin"], f["cjk"], f["body"], dict(alignment=centre, line_spacing=1.0,
                                                           space_before=Pt(6), keep_with_next=True)),
            "TOC Title": (f["latin"], f["cjk_heading"], f["h1"], dict(alignment=centre, space_before=Pt(24),
                                                                     space_after=Pt(18))),
        }
        names = {s.name for s in st}
        for name, (latin, cjk, size, fmt) in spec.items():
            if name in names:
                continue
            s = st.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
            s.base_style = st["Normal"]
            set_fonts(s.element, latin, cjk, size)
            s.paragraph_format.first_line_indent = Pt(0)
            for k, v in fmt.items():
                setattr(s.paragraph_format, k, v)

    # ---- inline text
    def runs(self, par, text, size=None, refs=False):
        if self.lang == "zh":  # 见 @tab:x 所示 → 见表 3.1 所示: Word spaces CJK and Latin by itself
            text = re.sub(r"(?<=[\u4e00-\u9fff（，、])\s+(?=@(?:fig|tab|eq):)", "", text)
            text = re.sub(r"(@(?:fig|tab|eq):[A-Za-z0-9_\-]+)\s+(?=[\u4e00-\u9fff）。，、；])", r"\1", text)
        text = XREF.sub(self.xref, FNREF.sub(lambda m: f"\ue000{m[1]}\ue001", text))
        pos = 0
        for m in INLINE.finditer(text):
            self.plain(par, text[pos:m.start()], size, refs)
            bold, ital, sup, sub, code, math = m.groups()
            if math is not None:
                par._p.append(copy.deepcopy(next(self.math)))
            else:
                r = self.plain(par, bold or ital or sup or sub or code, size, refs)
                for run in r:
                    run.bold = bold is not None or None
                    run.italic = ital is not None or None
                    if sup is not None:  # superscript and subscript share w:vertAlign: set only the one used
                        run.font.superscript = True
                    elif sub is not None:
                        run.font.subscript = True
                    if code is not None:
                        set_fonts(run._r, self.f["mono"])
            pos = m.end()
        self.plain(par, text[pos:], size, refs)

    def plain(self, par, text, size, refs):
        out, pieces, pos = [], [], 0
        sup = self.cfg["citation"]["superscript_numeric"] and not refs and not self.in_refs
        if sup:
            for m in NUMCITE.finditer(text):
                pieces += [(text[pos:m.start()], False), (m[0], True)]
                pos = m.end()
        pieces.append((text[pos:], False))
        for piece, is_sup in pieces:
            for k, bit in enumerate(FNMARK.split(piece)):
                if k % 2:
                    self.footnote(par, bit)
                elif bit:
                    r = par.add_run(bit)
                    if size:
                        r.font.size = Pt(size)
                    if is_sup:
                        r.font.superscript = True
                    out.append(r)
        return out

    def footnote(self, par, key):
        """A footnote mark here and its text in the footnotes part; numbered in order of the marks."""
        if key not in self.notes:
            sys.exit(f"footnote [^{key}] has no text ([^{key}]: ...)")
        n = str(len(self.footnotes) + 1)
        ref = par.add_run()
        ref.font.superscript = True
        el = OxmlElement("w:footnoteReference")
        el.set(qn("w:id"), n)
        ref._r.append(el)
        fn = OxmlElement("w:footnote")
        fn.set(qn("w:id"), n)
        fn.append(OxmlElement("w:p"))
        p = Paragraph(fn[0], par._parent)
        p.paragraph_format.first_line_indent, p.paragraph_format.line_spacing = Pt(0), 1.0
        mark = p.add_run()
        mark.font.superscript, mark.font.size = True, Pt(self.f["footnote"])
        mark._r.append(OxmlElement("w:footnoteRef"))
        self.footnotes.append(fn)
        self.runs(p, " " + self.notes[key], size=self.f["footnote"])

    def xref(self, m):
        kind, key = m[1], f"{m[1]}:{m[2]}"
        if key not in self.labels:
            sys.exit(f"unknown cross-reference @{key}")
        n = self.labels[key]
        if kind == "eq":
            return f"{self.L['eq']}{self.L['gap']}({n})"
        return f"{self.L[kind]}{self.L['gap']}{n}"

    # ---- sections, headers, page numbers
    def new_section(self, fmt, start, header, chapter=""):
        s = self.doc.sections[-1] if self.first_section else self.doc.add_section(WD_SECTION.NEW_PAGE)
        self.first_section = False
        pg = s._sectPr.find(qn("w:pgNumType"))
        if pg is None:
            pg = OxmlElement("w:pgNumType")
            s._sectPr.append(pg)
        pg.attrib.clear()
        if fmt:
            pg.set(qn("w:fmt"), fmt)
        if start:
            pg.set(qn("w:start"), "1")
        if self.cfg["kind"] == "manuscript" and self.cfg.get("manuscript", {}).get("line_numbers", True):
            ln = OxmlElement("w:lnNumType")
            ln.set(qn("w:countBy"), "1")
            ln.set(qn("w:restart"), "continuous")
            s._sectPr.append(ln)
        for part in (s.header, s.footer):
            part.is_linked_to_previous = False
            for p in part.paragraphs[1:]:
                p._p.getparent().remove(p._p)
            part.paragraphs[0].clear()
        if header is None:
            return
        title = self.pg["header_text"] or self.cfg["title"]
        hp = s.header.paragraphs[0]
        if header == "title-chapter" and chapter:
            hp.paragraph_format.tab_stops.add_tab_stop(self.text_width, WD_TAB_ALIGNMENT.RIGHT)
            hp.add_run(f"{title}\t{chapter}")
        elif header in ("title", "title-chapter"):
            hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            hp.add_run(title)
        if header != "none":
            border(hp._p.get_or_add_pPr(), "w:pBdr", {"bottom": (6, "single")})
        fp = s.footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        field(fp, "PAGE", "1")

    # ---- cover, inner title page (扉页), declaration (声明)
    def line(self, text, size, cjk, bold=False, before=0, after=0, align=WD_ALIGN_PARAGRAPH.CENTER):
        p = self.doc.add_paragraph()
        p.alignment = align
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(before), Pt(after)
        p.paragraph_format.line_spacing = 1.2
        set_fonts(p.add_run(text)._r, self.f["latin"], cjk, size, bold)
        return p

    def cover(self, c, inner=False):
        """The cover ([cover]) or, with inner=True, the inner title page ([title_page]): Chinese and English
        titles, a table of fields with underlined values, and the date."""
        f, d = self.f, self.doc
        if c.get("logo"):
            p = d.add_paragraph(style="Figure")
            p.paragraph_format.space_before = Pt(36)
            p.add_run().add_picture(str(self.root / c["logo"]), width=Cm(c.get("logo_width_cm", 8)))
        elif c.get("institution"):
            self.line(c["institution"], 26, f["cjk_heading"], before=48)
        if c.get("doc_type"):
            self.line(c["doc_type"], 26, f["cjk_heading"], before=24, after=48)
        self.line(self.cfg["title"], f["cover_title"], f["cjk_heading"], before=96 if inner else 24)
        if self.cfg.get("title_en"):
            self.line(self.cfg["title_en"], 16, f["cjk"], bold=inner, before=24 if inner else 6)
        fields = c.get("fields", [])
        if fields:
            d.add_paragraph().paragraph_format.space_before = Pt(60)
            t = d.add_table(rows=len(fields), cols=2)
            t.alignment, t.autofit = WD_TABLE_ALIGNMENT.CENTER, False
            # label column wide enough for the longest label on one line (15 pt: ~0.56 cm per CJK character)
            lw = Cm(max(2.6, max(0.56 * len(HAN.findall(k)) + 0.3 * len(HAN.sub("", k)) for k, _ in fields) + 0.4))
            t.columns[0].width, t.columns[1].width = lw, Cm(7.5)  # grid widths: LibreOffice reads these
            for row, (k, v) in zip(t.rows, fields):
                row.cells[0].width, row.cells[1].width = lw, Cm(7.5)
                spread = WD_ALIGN_PARAGRAPH.DISTRIBUTE if HAN.search(k) else WD_ALIGN_PARAGRAPH.LEFT  # 学　号 / ID
                for cell, text, al in ((row.cells[0], k, spread),
                                       (row.cells[1], v, WD_ALIGN_PARAGRAPH.CENTER)):
                    p = cell.paragraphs[0]
                    p.alignment, p.paragraph_format.first_line_indent = al, Pt(0)
                    p.paragraph_format.space_before = Pt(6)
                    set_fonts(p.add_run(text)._r, f["latin"], f["cjk"], 15)
                border(row.cells[1]._tc.get_or_add_tcPr(), "w:tcBorders", {"bottom": (6, "single")})
        if c.get("date"):
            self.line(c["date"], 15, f["cjk"], before=72)

    def declaration(self, c):
        """The school's declaration text, word for word from its rules, then the signature lines."""
        f = self.f
        self.line(c.get("title", "原创性声明"), f["h1"], f["cjk_heading"], before=24, after=18)
        for text in c["text"].strip().split("\n\n"):
            self.runs(self.doc.add_paragraph(), re.sub(r"\s*\n\s*", " " if self.lang == "en" else "", text.strip()))
        for k, text in enumerate(c.get("sign", [])):
            p = self.line(text, f["body"], f["cjk"], before=48 if k == 0 else 12, align=WD_ALIGN_PARAGRAPH.LEFT)
            p.paragraph_format.left_indent = Cm(7)

    def title_page(self):
        m, f = self.cfg.get("manuscript", {}), self.f
        p = self.doc.add_paragraph()
        p.alignment, p.paragraph_format.first_line_indent = WD_ALIGN_PARAGRAPH.CENTER, Pt(0)
        r = p.add_run(self.cfg["title"])
        set_fonts(r._r, f["latin"], f["cjk_heading"], f["h1"], True)
        for text in [m.get("authors", "")] + m.get("affiliations", []) + [m.get("corresponding", "")]:
            if text:
                q = self.doc.add_paragraph()
                q.paragraph_format.first_line_indent = Pt(0)
                q.alignment = WD_ALIGN_PARAGRAPH.CENTER if text is m.get("authors") else WD_ALIGN_PARAGRAPH.LEFT
                self.runs(q, text)

    # ---- blocks
    def heading(self, b):
        lvl, text, num = b["level"], b["text"], b.get("num")
        self.in_refs = text.strip().lower() in REF_HEADINGS
        if "toc" in b["attr"]:
            if self.cfg["kind"] == "manuscript":  # journals have no table of contents
                return
            self.open_chapter(None, text)
            self.doc.add_paragraph(text or self.L["toc"], style="TOC Title")
            toc = self.doc.add_paragraph()
            toc.paragraph_format.first_line_indent = Pt(0)
            field(toc, f'TOC \\o "1-{self.pg["toc_depth"]}" \\h \\z \\u',
                  "右键“更新域”生成目录" if self.lang == "zh" else "Right-click → Update Field")
            return
        if lvl == 1:
            label = text
            if isinstance(num, int) and self.pg["heading_numbers"] == "chinese":
                label = f"{zh_num(num)}、{text}"
            elif num is not None:
                fmt = self.pg["chapter_format"] if isinstance(num, int) else \
                    ("附录{n}　{title}" if self.lang == "zh" else "Appendix {n}. {title}")
                label = fmt.format(n=num, title=text)
            self.open_chapter(num, label)
            h = self.doc.add_paragraph(label, style="Heading 1")
            if self.lang == "zh" and not HAN.search(label):  # ABSTRACT: bold, matching the weight of 黑体
                h.runs[0].bold = True
        else:
            label = f"{num}{'　' if self.lang == 'zh' else '. '}{text}" if num else text
            if num and num[0].isdigit() and self.pg["heading_numbers"] == "chinese":  # （一）, 1.
                k = int(num.split(".")[-1])
                label = f"（{zh_num(k)}）{text}" if lvl == 2 else f"{k}. {text}"
            self.doc.add_paragraph(label, style=f"Heading {lvl}")

    def open_chapter(self, num, label):
        hdr = self.pg["header"]
        if self.cfg["kind"] == "manuscript":
            if self.started and self.in_refs:
                self.page_break()
            self.started = True
            return
        if num is not None or self.main:
            if not self.main:
                self.main = True
                self.new_section("decimal", True, hdr, label)
            elif self.pg["chapter_new_page"]:
                self.new_section("decimal", False, hdr, label)
        elif self.started:
            self.page_break()
        self.started = True

    def page_break(self):
        self.doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    def figure(self, b):
        cap = f"{self.L['fig']}{self.L['gap']}{b['num']}{self.L['sep']}{b['caption']}"
        if self.cfg["kind"] == "manuscript" and not self.cfg.get("manuscript", {}).get("embed_figures", False):
            self.captions.append(cap)
            return
        p = self.doc.add_paragraph(style="Figure")
        w = self.text_width * float(b.get("width", 0.8))
        p.add_run().add_picture(str(self.root / b["path"]), width=int(w))
        c = self.doc.add_paragraph(style="Caption")
        self.runs(c, cap)

    def table(self, b):
        c = self.doc.add_paragraph(style="Caption")
        c.paragraph_format.space_before, c.paragraph_format.space_after = Pt(9), Pt(3)
        c.paragraph_format.keep_with_next = True
        label = f"{self.L['tab']}{self.L['gap']}{b['num']}"
        self.runs(c, f"{label}{self.L['sep']}{b['caption']}")
        zh, last = self.lang == "zh", len(b["parts"]) - 1
        for k, part in enumerate(b["parts"]):  # blocks of a large table, one after another over pages
            if k:
                table_mark(self.doc, continued(label, self.lang) + ("（接上页）" if zh else ""), True)
            self.table_part(b, part, label, keep=k < last)
            if k < last:
                table_mark(self.doc, "（接下页）" if zh else "(continued on next page)", False)
        self.spacer(6)

    def table_part(self, b, part, label, keep):
        ncol = len(part["head"])
        t = self.doc.add_table(rows=1 + len(part["rows"]), cols=ncol)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        cap = OxmlElement("w:tblCaption")  # alt text; also marks the table for continue_tables
        cap.set(qn("w:val"), label)
        t._tbl.tblPr.append(cap)
        ws = [float(x) for x in b["widths"].split(",")] if "widths" in b else []
        ws = ws if len(ws) == ncol else [1.0] * ncol
        ws = [int(self.text_width * w / sum(ws)) for w in ws]
        t.autofit = False
        for col, w in zip(t.columns, ws):
            col.width = w
        al = {"l": WD_ALIGN_PARAGRAPH.LEFT, "c": WD_ALIGN_PARAGRAPH.CENTER, "r": WD_ALIGN_PARAGRAPH.RIGHT}
        last = len(t.rows) - 1
        for i, row in enumerate(t.rows):
            trpr = row._tr.get_or_add_trPr()
            trpr.append(OxmlElement("w:cantSplit"))
            if i == 0:
                trpr.append(OxmlElement("w:tblHeader"))
            cells = part["head"] if i == 0 else part["rows"][i - 1]
            for j, cell in enumerate(row.cells):
                cell.width = ws[j]
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                p = cell.paragraphs[0]
                p.paragraph_format.first_line_indent = Pt(0)
                p.paragraph_format.line_spacing = 1.15
                p.paragraph_format.space_before = p.paragraph_format.space_after = Pt(2)
                p.paragraph_format.keep_with_next = i == 0 or keep and i == last  # header with the first row
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i == 0 else al[part["align"][j]]
                self.runs(p, cells[j] if j < len(cells) else "", size=self.f["caption"])
                sides = {}
                if i == 0:
                    sides = {"top": (12, "single"), "bottom": (6, "single")}
                if i == last:
                    sides["bottom"] = (12, "single")
                if sides:
                    border(cell._tc.get_or_add_tcPr(), "w:tcBorders", sides)

    def spacer(self, pt):
        p = self.doc.add_paragraph()
        p.paragraph_format.line_spacing_rule, p.paragraph_format.line_spacing = WD_LINE_SPACING.EXACTLY, Pt(pt)

    def equation(self, b):
        t = self.doc.add_table(rows=1, cols=3)
        t.alignment, t.autofit = WD_TABLE_ALIGNMENT.CENTER, False
        side = Cm(1.6)
        for col, w in zip(t.columns, (side, self.text_width - 2 * side, side)):
            col.width = w
        for cell, w in zip(t.rows[0].cells, (side, self.text_width - 2 * side, side)):
            cell.width = w
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            cell.paragraphs[0].paragraph_format.first_line_indent = Pt(0)
            cell.paragraphs[0].paragraph_format.line_spacing = 1.0
        mid = t.rows[0].cells[1].paragraphs[0]
        mid.alignment = WD_ALIGN_PARAGRAPH.CENTER
        mid._p.append(copy.deepcopy(next(self.math)))
        right = t.rows[0].cells[2].paragraphs[0]
        right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        right.add_run(f"({b['num']})")

    def code(self, b):
        for k, line in enumerate(b["text"].split("\n")):
            p = self.doc.add_paragraph(style="Code")
            sides = {"left": (4, "single"), "right": (4, "single")}
            if k == 0:
                sides["top"] = (4, "single")
            if k == b["text"].count("\n"):
                sides["bottom"] = (4, "single")
            border(p._p.get_or_add_pPr(), "w:pBdr", sides)
            r = p.add_run(line or " ")
            set_fonts(r._r, self.f["mono"], self.f["cjk"], 9)

    def paragraph(self, b):
        text = b["text"]
        if self.in_refs:
            self.runs(self.doc.add_paragraph(style="Reference"), text, refs=True)
        elif self.after_float and re.match(r"^(注|Note)[：:]", text):
            if self.after_float == "fig" and self.captions and self.cfg["kind"] == "manuscript" \
                    and not self.cfg.get("manuscript", {}).get("embed_figures", False):
                cap = self.captions[-1].rstrip()  # the figure is listed at the end, and so is its note
                self.captions[-1] = cap + ("" if cap.endswith((".", "。")) else ".") + " " + XREF.sub(self.xref, text)
                return
            self.runs(self.doc.add_paragraph(style="Note"), text)
        else:
            p = self.doc.add_paragraph()
            if KEYWORDS.match(text):  # 关键词 starts at the margin
                p.paragraph_format.first_line_indent = Pt(0)
            self.runs(p, text)

    def build(self, blocks):
        self.labels = number(blocks, self.pg["numbering"], self.pg.get("appendix_sep"))
        exprs = []
        for k, b in blocks:
            if k == "eq":
                exprs.append((b["tex"], True))
            elif k in ("p", "h"):
                exprs += [(m[6], False) for m in INLINE.finditer(b["text"]) if m[6] is not None]
            elif k in ("fig", "tab"):
                cells = [b["caption"]] + ([c for t in b["parts"] for c in t["head"] + sum(t["rows"], [])]
                                          if k == "tab" else [])
                for c in cells:
                    exprs += [(m[6], False) for m in INLINE.finditer(c) if m[6] is not None]
        self.math = iter(omml(exprs))
        self.first_section, self.main, self.started, self.captions = True, False, False, []
        self.notes, self.footnotes = {b["id"]: b["text"] for k, b in blocks if k == "fn"}, []
        kind = self.cfg["kind"]
        if kind == "manuscript":
            self.new_section("decimal", True, None)
            self.title_page()
            self.page_break()
        else:
            pages = [(self.cover, self.cfg[k], k == "title_page") for k in ("cover", "title_page") if k in self.cfg]
            if "declaration" in self.cfg:
                pages.append((self.declaration, self.cfg["declaration"]))
            if pages:  # unnumbered pages before the abstract
                self.new_section(None, False, None)
                for k, (fn, *args) in enumerate(pages):
                    if k:
                        self.page_break()
                    fn(*args)
            self.new_section(self.pg["front_numbering"], True, "title" if self.pg["header"] != "none" else "none")
        handlers = {"h": self.heading, "fig": self.figure, "tab": self.table, "eq": self.equation,
                    "code": self.code, "p": self.paragraph,
                    "break": lambda b: self.page_break(), "fn": lambda b: None}
        for k, b in blocks:
            handlers[k](b)
            self.after_float = k if k in ("fig", "tab") else ""
        if self.captions:
            self.page_break()
            self.doc.add_paragraph("Figure captions", style="Heading 1")
            for cap in self.captions:
                p = self.doc.add_paragraph()
                p.paragraph_format.first_line_indent = Pt(0)
                self.runs(p, cap)
        if self.footnotes:
            add_footnotes(self.doc, self.footnotes, self.pg["footnote_numbers"])
        if self.lang == "zh":
            cjk_punct_fonts(self.doc, self.f["cjk"])
        return self.doc


def continue_tables(path, lang):
    """Split each table where it runs over a page break and open the next page with 续表 / "(continued)", the
    header row repeated and no caption. Pages come from LibreOffice; one split per rendering, since a split moves
    the pages after it. Returns the number of splits, or None without LibreOffice."""
    work, splits = Path(tempfile.mkdtemp(prefix="ar_rows_")), 0
    try:
        while True:
            if not lo_export.run(path, work / "rows.json", rows=True):
                return None
            pages = json.loads((work / "rows.json").read_text(encoding="utf-8"))
            doc = Document(str(path))
            tables = doc.element.body.findall(qn("w:tbl"))
            if len(tables) != len(pages):
                print("WARN  tables in headers or text boxes: continued tables not checked")
                return splits
            for tbl, rows in zip(tables, pages):
                cap = tbl.tblPr.find(qn("w:tblCaption"))
                r = next((r for r in range(1, len(rows)) if rows[r][0] != rows[r - 1][0]), 0)
                if cap is not None and r > 1:
                    r = max(2, r - 1)  # one row of slack: the closing rule adds height, Word may set fewer rows
                    break
            else:
                return splits
            new = copy.deepcopy(tbl)
            for tr in tbl.findall(qn("w:tr"))[r:]:
                tbl.remove(tr)
            for tr in new.findall(qn("w:tr"))[1:r]:
                new.remove(tr)
            for tc in tbl.findall(qn("w:tr"))[-1].findall(qn("w:tc")):  # close the first part with the bottom rule
                border(tc.get_or_add_tcPr(), "w:tcBorders", {"bottom": (12, "single")})
            mark = table_mark(doc, continued(cap.get(qn("w:val")), lang), True)._p
            tbl.addnext(mark)
            mark.addnext(new)
            doc.save(str(path))
            splits += 1
    finally:
        shutil.rmtree(work, ignore_errors=True)


def main():
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    conf = Path(sys.argv[1]).resolve()
    user = tomllib.loads(conf.read_text(encoding="utf-8"))
    base = merge(DEFAULTS, {"page": KIND_DEFAULTS.get(user.get("kind", "report"), {})})
    if user.get("lang") == "en":
        base = merge(base, {"page": {"chapter_format": "{n}. {title}"}})
    cfg = merge(base, user)
    root = conf.parent
    blocks = parse((root / cfg["md"]).read_text(encoding="utf-8"))
    doc = Builder(cfg, root).build(blocks)
    out = root / cfg["output"]
    finish(doc, out)
    print(f"{out}  ({sum(k == 'fig' for k, _ in blocks)} figures, {sum(k == 'tab' for k, _ in blocks)} tables, "
          f"{sum(k == 'eq' for k, _ in blocks)} equations)")
    if cfg["page"]["continued_tables"] and any(k == "tab" for k, _ in blocks):
        n = continue_tables(out, cfg["lang"])
        if n is None:
            print("WARN  LibreOffice not found: tables running over a page have no 续表 line; check with check_pdf.py")
        elif n:
            print(f"{n} table(s) split at a page break and continued on the next page")


if __name__ == "__main__":
    main()
