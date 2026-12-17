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

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import XmlPart
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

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


FOOTNOTES_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"
NOTE_FORMATS = {"decimal": "decimal", "circle": "decimalEnclosedCircleChinese"}  # 1 2 3 / ① ② ③
AFTER_FOOTNOTE_PR = {qn(f"w:{t}") for t in ("endnotePr", "compat", "docVars", "rsids", "themeFontLang",
                                            "clrSchemeMapping", "shapeDefaults", "decimalSymbol", "listSeparator")} \
    | {f"{{{M_NS}}}mathPr"}


def add_footnotes(doc, notes, numbers="decimal"):
    """Put the w:footnote elements in the footnotes part (a template's own notes are replaced, its separators
    kept) and set the number format: decimal or circle (① ②, as many Chinese rules ask)."""
    sep = "".join(f'<w:footnote w:type="{t}" w:id="{i}"><w:p><w:pPr><w:spacing w:after="0" w:line="240" '
                  f'w:lineRule="auto"/></w:pPr><w:r><w:{t}/></w:r></w:p></w:footnote>'
                  for i, t in ((-1, "separator"), (0, "continuationSeparator")))
    rel = next((r for r in doc.part.rels.values() if r.reltype == RT.FOOTNOTES), None)
    if rel is None:
        root = parse_xml(f"<w:footnotes {nsdecls('w')}>{sep}</w:footnotes>")
        doc.part.relate_to(XmlPart(PackURI("/word/footnotes.xml"), FOOTNOTES_CT, root, doc.part.package),
                           RT.FOOTNOTES)
    else:
        part = rel.target_part
        root = part.element if isinstance(part, XmlPart) else parse_xml(part.blob)
        for fn in root.findall(qn("w:footnote")):
            if fn.get(qn("w:type")) is None:
                root.remove(fn)
    root.extend(notes)
    if rel is not None and not isinstance(rel.target_part, XmlPart):
        rel.target_part._blob = root.xml.encode()
    settings = doc.settings.element  # Word reads the format from settings, LibreOffice from each section
    pr = settings.find(qn("w:footnotePr"))
    if pr is None:
        pr = OxmlElement("w:footnotePr")
        later = next((e for e in settings if e.tag in AFTER_FOOTNOTE_PR), None)
        if later is None:
            settings.append(pr)
        else:
            later.addprevious(pr)
    for e in pr.findall(qn("w:numFmt")):
        pr.remove(e)
    fmt = OxmlElement("w:numFmt")
    fmt.set(qn("w:val"), NOTE_FORMATS[numbers])
    pr.insert(1 if pr.find(qn("w:pos")) is not None else 0, fmt)  # numFmt follows pos
    for s in doc.sections:  # footnotePr follows the header and footer references
        sect = s._sectPr
        for e in sect.findall(qn("w:footnotePr")):
            sect.remove(e)
        refs = sect.findall(qn("w:headerReference")) + sect.findall(qn("w:footerReference"))
        own = OxmlElement("w:footnotePr")
        own.append(copy.deepcopy(fmt))
        if refs:
            refs[-1].addnext(own)
        else:
            sect.insert(0, own)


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
            if item.is_dir():
                continue  # Word Online / cloud co-editing rejects .docx archives with directory entries
            zout.writestr(item, parts[item.filename])
