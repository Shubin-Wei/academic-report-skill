"""Readers for audit_report.py: Markdown (build_docx.py source), Word and LaTeX → items in document order.

Each item is (kind, text, where): h heading, p paragraph, cap caption, ref reference-list entry; LaTeX adds cite
and bibkey; numeric marks the numeric citation style; plaincite is a [n] not set as superscript; qfont is a
Chinese quote in a Western font (Word); drawn is a diagram drawn in the document (Mermaid, TikZ, Word shapes)."""
import re
import sys
from collections import Counter
from pathlib import Path

from audit_language import HAN

CAP = re.compile(r"^\s*(图|表|Fig\.|Figure|Table)\s*([A-Z]?\d+(?:[.\-]\d+)?)")
NUMCITE = r"\[\d+(?:\s*[,，\-–]\s*\d+)*\]"
CJK_FONT = r"[\u4e00-\u9fff]|Sim|Song|Hei|Kai|Fang|Ming|CJK|Han|YaHei|DengXian|STX|Mincho|Gothic|Noto S\w+ SC"
DRAWN_MD = re.compile(r"^```\s*(mermaid|dot|graphviz|plantuml|flowchart)\b", re.M)
DRAWN_DOCX = [("<wps:wsp", "Word shapes"), ("<wpg:wgp", "Word shape groups"), ("<wpc:wpc", "Word drawing canvas"),
              ("dgm:relIds", "SmartArt"), ("<v:rect", "VML shapes"), ("<v:oval", "VML shapes"),
              ("<v:line", "VML shapes")]


def read(path):
    """Items in document order: (kind, text, where); kind ∈ h, p, cap, ref."""
    suf = path.suffix.lower()
    if suf == ".md":
        return read_md(path)
    if suf == ".docx":
        return read_docx(path)
    if suf == ".tex":
        return read_tex(path)
    return [("p", t.strip(), "") for t in path.read_text(encoding="utf-8").split("\n\n") if t.strip()]


def read_md(path):
    sys.path.insert(0, str(Path(__file__).parent))
    from report_md import FNREF, XREF, REF_HEADINGS, number, parse
    blocks = parse(path.read_text(encoding="utf-8"))
    labels = number(blocks)
    zh = len(re.findall(HAN, path.read_text(encoding="utf-8"))) > 50
    names = {"fig": "图", "tab": "表", "eq": "式"} if zh else {"fig": "Fig. ", "tab": "Table ", "eq": "Eq. "}

    def sub(t):  # cross-references as printed; footnote marks dropped
        return XREF.sub(lambda m: f"{names[m[1]]}{labels.get(m[1] + ':' + m[2], '?')}", FNREF.sub("", t))
    items, refs, where = [], False, ""
    items += [("drawn", f"```{m[1]} block", "") for m in DRAWN_MD.finditer(path.read_text(encoding="utf-8"))]
    toml = path.with_name("report.toml")
    if toml.exists() and re.search(r"^\s*superscript_numeric\s*=\s*false", toml.read_text(encoding="utf-8"), re.M):
        items.append(("plaincite", "superscript_numeric = false in report.toml", ""))
    for k, b in blocks:
        if k == "h":
            refs = b["text"].strip().lower() in REF_HEADINGS
            where = b["text"]
            items.append(("h", b["text"], where))
        elif k == "p":
            items.append(("ref" if refs else "p", sub(b["text"]), where))
        elif k == "fn":
            items.append(("p", sub(b["text"]), where))
        elif k in ("fig", "tab"):
            items.append(("cap", f"{names[k]}{b['num']}{'　' if zh else '. '}{sub(b['caption'])}", where))
    return items


def read_docx(path):
    from docx import Document
    doc = Document(str(path))
    items, refs, where = [], False, ""
    xml = doc.element.xml
    items += [("drawn", name, "") for tag, name in DRAWN_DOCX if tag in xml]
    for p in doc.paragraphs:
        t, style = p.text.strip(), p.style.name.lower()
        if not t or style.startswith("toc") or "TOC \\" in p._p.xml:  # the table of contents repeats headings
            continue
        if not refs:
            items += docx_marks(doc, p, where)
        if style.startswith("heading") or style.startswith("标题"):
            refs = re.sub(r"^[\d.\s　]+", "", t).lower() in ("参考文献", "references")
            where = t
            items.append(("h", re.sub(r"^(第.{1,3}章|[\d.]+|附录\s*[A-Z])\s*", "", t), where))
        elif refs:
            items.append(("ref", t, where))
        elif style == "caption" or CAP.match(t) and len(t) < 60 and not t.endswith("。"):
            items.append(("cap", t, where))
        else:
            items.append(("p", t, where))
    return items


def docx_marks(doc, p, where):
    """Run-level facts the text alone does not show: [n] not set as superscript, quotes in a Western font."""
    from docx.oxml.ns import qn
    out, plain = [], ""
    for r in p.runs:
        plain += "\0" * len(r.text) if r.font.superscript else r.text
        if re.search(r"[“”‘’]", r.text) and re.search(HAN, p.text):
            rf = r._r.rPr.rFonts if r._r.rPr is not None else None
            if rf is None or rf.get(qn("w:hint")) != "eastAsia":
                font = rf.get(qn("w:hAnsi")) if rf is not None else None
                font = font or style_font(doc, r.style) or style_font(doc, p.style) or default_font(doc)
                if not font or not re.search(CJK_FONT, font, re.I):
                    q = re.search(r"[“”‘’]", r.text)
                    out.append(("qfont", f"…{r.text[max(0, q.start() - 8): q.end() + 8]}… ({font or 'theme font'})",
                                where))
    out += [("plaincite", m[0], where) for m in re.finditer(NUMCITE, plain)]
    return out


def style_font(doc, style):
    from docx.oxml.ns import qn
    while style is not None:
        rf = style.element.find(f"{qn('w:rPr')}/{qn('w:rFonts')}")
        if rf is not None and rf.get(qn("w:hAnsi")):
            return rf.get(qn("w:hAnsi"))
        style = style.base_style
    return None


def default_font(doc):
    from docx.oxml.ns import qn
    rf = doc.styles.element.find(f"{qn('w:docDefaults')}/{qn('w:rPrDefault')}/{qn('w:rPr')}/{qn('w:rFonts')}")
    return rf.get(qn("w:hAnsi")) if rf is not None else None


def read_text_robust(path):
    """Read text defensively: UTF-8 (with BOM) -> GB18030 -> UTF-8 replace."""
    data = Path(path).read_bytes()
    try:
        return data.decode("utf-8-sig"), None
    except UnicodeDecodeError:
        pass
    try:
        return data.decode("gb18030"), f"{Path(path).name}: decoded as GB18030 (convert to UTF-8)"
    except UnicodeDecodeError:
        return data.decode("utf-8", errors="replace"), f"{Path(path).name}: invalid encoding (characters replaced)"


def _is_within(path, root):
    try:
        path.relative_to(root)
        return True
    except ValueError:
        return False


def tex_source(path, seen=None, root=None, issues=None):
    path = Path(path).resolve()
    root = path.parent if root is None else Path(root).resolve()
    seen = set() if seen is None else seen
    seen.add(path)
    raw_text, warn = read_text_robust(path)
    if warn and issues is not None:
        issues.append(("encoding", warn, path.name))
    s = re.sub(r"(?<!\\)%.*", "", raw_text)

    def inc(m):
        raw = m[1].strip()
        cand_raw = Path(raw if raw.endswith(".tex") else raw + ".tex")
        if cand_raw.is_absolute():
            if issues is not None:
                issues.append(("include_outside", raw, path.name))
            return ""
        cand = (path.parent / cand_raw).resolve()
        if not cand.exists() and path.parent != root:
            alt = (root / cand_raw).resolve()
            if alt.exists():
                cand = alt
        if not _is_within(cand, root):
            if issues is not None:
                issues.append(("include_outside", raw, path.name))
            return ""
        return tex_source(cand, seen, root=root, issues=issues) if cand.is_file() and cand not in seen else ""
    return re.sub(r"\\(?:input|include|subfile)\{([^}]+)\}", inc, s)


def read_tex(path):
    """Headings, paragraphs, captions and references of a LaTeX document.

    Floats are numbered in order of appearance per kind; \\ref{label} becomes the same number, so mentions and
    captions can be compared without compiling. \\cite keys are checked against \\bibitem keys (from the
    thebibliography environment or the .bbl that BibTeX writes)."""
    issues = []
    s = tex_source(path, issues=issues)
    numeric = re.search(r"\\usepackage\[[^\]]*\bnumeric\b[^\]]*\]\{reportstyle\}|gbt7714-numerical|"
                        r"\\usepackage\[[^\]]*\bsuper\b[^\]]*\]\{gbt7714\}", s)
    s = s[s.find("\\begin{document}"):] if "\\begin{document}" in s else s
    drawn = [("drawn", m[0], "") for m in re.finditer(r"\\begin\{(?:tikzpicture|forest|pspicture|picture)\}.*?"
                                                     r"\\end\{(?:tikzpicture|forest|pspicture|picture)\}|"
                                                     r"\\smartdiagram|\\digraph|\\mermaid", s, re.S)
             if "\\begin{axis}" not in m[0]]  # pgfplots axes plot data
    drawn = [(k, t.split("}")[0] + "}", w) for k, t, w in drawn]
    bbl = path.with_suffix(".bbl")
    bib = s + (bbl.read_text(errors="ignore") if bbl.exists() else "")
    keys = re.findall(r"\\bibitem(?:\[[^\]]*\])?\{([^}]+)\}|\\entry\{([^}]+)\}", bib)  # BibTeX or biblatex
    items = [("bibkey", k, "") for pair in keys for k in pair if k]
    s = re.sub(r"\\begin\{thebibliography\}.*?\\end\{thebibliography\}", " ", s, flags=re.S)
    if not items and (m := re.search(r"(参考文献|References)[^\n]*\n(.*?)\\begin\{(list|itemize|enumerate)\}(.*?)"
                                     r"\\end\{\3\}", s, re.S)):  # a hand-written reference list
        items = [("ref", clean_tex(e), "") for e in re.split(r"\\item\b", m[4])[1:]]
        s = s[:m.start(4)] + s[m.end(4):]
    s = re.sub(r"[{=]-?[\d.]+\s*(?:cm|mm|pt|bp|em|ex|in)\b", "{", s)
    labels, n, floats = {}, Counter(), []

    def float_env(m):
        kind = "图" if m[1] == "figure" else "表"
        n[kind] += 1
        for lab in re.findall(r"\\label\{([^}]+)\}", m[2]):
            labels[lab] = (kind, str(n[kind]))
        cap = re.search(r"\\caption(?:\[[^\]]*\])?\{", m[2])
        floats.append(f"{kind} {n[kind]} " + clean_tex(braced(m[2], cap.end()) if cap else ""))
        return f"\n\nFLOAT{len(floats) - 1}\n\n"
    s = re.sub(r"\\begin\{(figure|table)\*?\}(.*?)\\end\{\1\*?\}", float_env, s, flags=re.S)
    s = re.sub(r"\\begin\{(equation|align|gather|multline|lstlisting|verbatim)\*?\}.*?\\end\{\1\*?\}", " ", s,
               flags=re.S)
    s = re.sub(r"\\begin\{(tabular|tabularx|titlepage)\*?\}.*?\\end\{\1\*?\}", " ", s, flags=re.S)  # cover tables
    s = strip_commands(s, SETUP_COMMANDS)
    s = re.sub(r"\$\$.*?\$\$|\\\[.*?\\\]", " ", s, flags=re.S)
    s = re.sub(r"(?<!\\)\$[^$]*\$", "X", s)

    def ref(m):
        kind, num = labels.get(m[2], ("", "?"))
        return num if m[1] == "" else f"{kind} {num}"
    s = re.sub(r"(?:图|表|Fig\.|Figure|Table)?[~\s]*\\(c|C|auto|)ref\{([^}]+)\}",
               lambda m: (m[0].split("\\")[0].rstrip("~ ") + " " + ref(m)) if m[1] == "" else ref(m), s)
    where = ""
    for chunk in re.split(r"\n\s*\n", s):
        if m := re.fullmatch(r"\s*FLOAT(\d+)\s*", chunk):
            items.append(("cap", floats[int(m[1])], where))
            continue
        for h in re.finditer(r"\\(chapter|section|subsection|subsubsection)\*?\{([^}]*)\}", chunk):
            where = h[2]
            items.append(("h", h[2], where))
        items += [("cite", k.strip(), where) for g in re.findall(r"\\\w*cite\w*\*?(?:\[[^\]]*\])*\{([^}]+)\}", chunk)
                  for k in g.split(",")]
        text = clean_tex(re.sub(r"\\(chapter|section|subsection|subsubsection)\*?\{[^}]*\}", " ", chunk))
        if len(text) > 15:
            items.append(("p", text, where))
            items += [("plaincite", m[0], where) for m in re.finditer(NUMCITE, text)]  # typed, not \\cite
    return items + drawn + issues + ([("numeric", "", "")] if numeric else [])


SETUP_COMMANDS = ("definecolor", "colorlet", "lstset", "lstdefinestyle", "lstdefinelanguage", "newcommand",
                  "renewcommand", "ctexset", "captionsetup", "hypersetup", "setlength", "setcounter")


def strip_commands(s, names):
    """Drop set-up commands with all their [..] and {..} arguments (colour codes are not numbers in the text)."""
    out, pos = [], 0
    for m in re.finditer(r"\\(?:" + "|".join(names) + r")\*?(?![A-Za-z])", s):
        if m.start() < pos:
            continue
        out.append(s[pos:m.start()])
        j = m.end()
        while True:
            k = j + len(s[j:]) - len(s[j:].lstrip())
            if k < len(s) and s[k] == "{":
                j = k + 1 + len(braced(s, k + 1)) + 1
            elif k < len(s) and s[k] == "[":
                j = s.find("]", k) + 1 or len(s)
            else:
                break
        pos = j
    return "".join(out) + s[pos:]


def braced(s, i):
    """Text of a {...} group whose opening brace ends at index i."""
    depth = 1
    for j in range(i, len(s)):
        depth += {"{": 1, "}": -1}.get(s[j], 0)
        if depth == 0:
            return s[i:j]
    return s[i:]


TEX_DROP = r"label|includegraphics|[vh]space|setlength|addcontentsline|markright|fontsize|zihao|setstretch|" \
           r"begin|end|phantomsection|newpage|clearpage|rule|bibitem|item|selectfont|centering|par|noindent"


def clean_tex(t):
    t = re.sub(rf"\\(?:{TEX_DROP})\b\*?(?:\[[^\]]*\])?(?:\{{[^}}]*\}})*", " ", t)
    t = re.sub(r"\\(?:cite[pt]?|citep|citet|parencite|textcite)\*?(?:\[[^\]]*\])*\{[^}]*\}", "[cite]", t)
    t = re.sub(r"\\[A-Za-z]+\*?(?:\[[^\]]*\])?", " ", t)
    t = t.replace("~", " ").replace("{", "").replace("}", "")
    return re.sub(r"\s+", " ", t).strip()
