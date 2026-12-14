"""docx_ooxml.py: low-level OOXML helpers for build_docx.py (fonts, borders, fields, equations, saving)."""
import copy
import io
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


# ---------------------------------------------------------------- equations via pandoc
def omml(exprs):
    """LaTeX → OMML elements (one per expression), converted by pandoc in a single call."""
    if not exprs:
        return []
    exe = shutil.which("pandoc")
    if exe is None:
        try:
            import pypandoc
            exe = pypandoc.get_pandoc_path()
        except Exception:
            sys.exit("equations need pandoc: install it, or `pip install pypandoc_binary`")
    src = "\n\n".join(f"$${t}$$" if disp else f"${t}$" for t, disp in exprs)
    with tempfile.TemporaryDirectory() as d:
        out = Path(d) / "m.docx"
        subprocess.run([exe, "-f", "markdown", "-t", "docx", "-o", str(out)], input=src.encode(), check=True)
        xml = zipfile.ZipFile(out).read("word/document.xml")
    from lxml import etree
    body = etree.fromstring(xml).find(qn("w:body"))
    res = []
    for p in body.iter(qn("w:p")):
        el = p.find(f"{{{M_NS}}}oMathPara")
        el = el if el is not None else p.find(f"{{{M_NS}}}oMath")
        if el is not None:
            res.append(el)
    if len(res) != len(exprs):
        sys.exit(f"pandoc returned {len(res)} equations for {len(exprs)} expressions; check the LaTeX")
    return res


# ---------------------------------------------------------------- low-level formatting
def set_fonts(rpr_parent, latin=None, cjk=None, size=None, bold=None):
    """Fonts on a run or a style (removes theme fonts so the named fonts are used)."""
    rpr = rpr_parent.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        rf.attrib.pop(qn(a), None)
    if latin:
        for a in ("w:ascii", "w:hAnsi", "w:cs"):
            rf.set(qn(a), latin)
    if cjk:
        rf.set(qn("w:eastAsia"), cjk)
    if size:
        for tag in ("w:sz", "w:szCs"):
            el = rpr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                rpr.append(el)
            el.set(qn("w:val"), str(int(round(size * 2))))
    if bold is not None:
        for tag in ("w:b", "w:bCs"):
            el = rpr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                rpr.append(el)
            el.set(qn("w:val"), "1" if bold else "0")


def border(el_pr, tag, side_vals):
    """Add <w:tag><w:top .../>...</w:tag> borders; side_vals = {"top": (sz_eighths, val)}."""
    box = el_pr.find(qn(tag))
    if box is None:
        box = OxmlElement(tag)
        el_pr.append(box)
    for side, (sz, val) in side_vals.items():
        e = OxmlElement(f"w:{side}")
        e.set(qn("w:val"), val)
        e.set(qn("w:sz"), str(sz))
        e.set(qn("w:space"), "1" if tag == "w:pBdr" else "0")
        e.set(qn("w:color"), "000000")
        box.append(e)


def field(par, code, placeholder=""):
    """Insert a Word field (PAGE, TOC ...)."""
    def fld(t):
        r = OxmlElement("w:r")
        c = OxmlElement("w:fldChar")
        c.set(qn("w:fldCharType"), t)
        if t == "begin":
            c.set(qn("w:dirty"), "true")
        r.append(c)
        par._p.append(r)
    fld("begin")
    r = OxmlElement("w:r")
    t = OxmlElement("w:instrText")
    t.set(qn("xml:space"), "preserve")
    t.text = f" {code} "
    r.append(t)
    par._p.append(r)
    fld("separate")
    par.add_run(placeholder)
    fld("end")


# ---------------------------------------------------------------- post-processing
def cjk_punct_fonts(doc, cjk, chars="“”‘’…—·"):
    """Chinese documents: set “ ” ‘ ’ … — · in the Chinese font wherever they are (body, tables, headers,
    footers, fields). Word shares these characters with English and prints them in the run's Western font,
    i.e. as narrow English quotes, unless they sit in a run of their own with a Chinese font."""
    split = re.compile(f"([{chars}])")
    roots = [doc.element.body] + [r.target_part.element for r in doc.part.rels.values()
                                  if r.reltype.endswith(("/header", "/footer"))]
    for root in roots:
        for r in list(root.iter(qn("w:r"))):
            kids = [k for k in r if k.tag != qn("w:rPr")]
            if len(kids) != 1 or kids[0].tag != qn("w:t") or not split.search(kids[0].text or ""):
                continue
            for part in split.split(kids[0].text):
                if not part:
                    continue
                new = copy.deepcopy(r)
                t = new.find(qn("w:t"))
                t.text = part
                t.set(qn("xml:space"), "preserve")
                if split.fullmatch(part):
                    set_fonts(new, cjk, cjk)
                r.addprevious(new)
            r.getparent().remove(r)


def finish(doc, out):
    """Save, ask Word to update fields on open, and drop the Courier / MS Mincho leftovers of python-docx's
    default template (Word reports them as restricted fonts when exporting PDF)."""
    upd = OxmlElement("w:updateFields")
    upd.set(qn("w:val"), "true")
    doc.settings.element.append(upd)
    buf = io.BytesIO()
    doc.save(buf)
    zin = zipfile.ZipFile(io.BytesIO(buf.getvalue()))
    macro = re.compile(rb'<w:style [^>]*w:styleId="MacroText(?:Char)?".*?</w:style>', re.S)
    parts = {n: zin.read(n) for n in zin.namelist()}
    for n in ("word/styles.xml", "word/stylesWithEffects.xml"):
        if n in parts:
            parts[n] = macro.sub(b"", parts[n])
    used = set()
    for n, data in parts.items():
        if n.endswith(".xml") and n != "word/fontTable.xml":
            used |= set(re.findall(rb'w:(?:ascii|hAnsi|eastAsia|cs)="([^"]+)"', data))
    parts["word/fontTable.xml"] = re.sub(rb'<w:font w:name="([^"]+)">.*?</w:font>',
                                         lambda m: m[0] if m[1] in used else b"", parts["word/fontTable.xml"],
                                         flags=re.S)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            zout.writestr(item, parts[item.filename])
