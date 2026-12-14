#!/usr/bin/env python3
"""audit_report.py: check the wording, citations, figures and tables of a report.

    python audit_report.py report.md        # build_docx.py source
    python audit_report.py report.docx      # any Word file
    python audit_report.py main.tex         # LaTeX (follows \\input/\\include; reads main.log if present)
    python audit_report.py report.md --lang en   # force the language (default: detected)
    python audit_report.py report.md --max-numbers 4   # numeric values allowed per paragraph (default 5)

Checks (FAIL must be fixed; each WARN is read in context and either fixed or kept for a reason):
  C1 citations ↔ reference list: every citation has an entry and every entry is cited (FAIL);
     numeric style: first citations in order 1, 2, 3 … (FAIL)
  C2 Chinese text mixing "Smith 等" and "Smith et al." (WARN)
  F1 every figure and table is mentioned in the text and first mentioned before it appears (FAIL)
  F3 figures, tables and text together: no figure or no table at all (FAIL); more than --plain characters
     (Chinese) or --plain/2 words (English) of body text in a row without a figure or table, about two pages
     (WARN); the abstract and reference list are left out
  F2 captions: numbering in order (FAIL); Chinese caption ending in 。, separate 资料来源 lines (WARN)
  H1 headings: questions or full stops (FAIL); other punctuation, longer than 25 characters / 15 words (WARN)
  N1 a paragraph carrying more than --max-numbers numeric values (WARN): describe the pattern in words and
     keep the key numbers; lists of values belong in a table (citations, figure/equation/section numbers,
     years and inline maths are not counted)
  Z1 straight quotes "" '' in Chinese text (FAIL); half-width ,;:?!() between Chinese characters (WARN)
  Z2 colloquial words, absolute claims, defensive hedges, AI-style phrases (WARN, with context)
  Z3 number and unit without a space, e.g. 5km; in Word/Markdown, a typed space between Chinese and Latin
     letters or digits (WARN; Word inserts that gap itself)
  S1 "显著/significant" with no statistical test nearby (WARN)
  E1 English: contractions, AI-style words, stacked hedges (WARN)
The summary line also gives the abstract length and keyword count when there is an abstract, and the
numeric values per 1000 characters of text.
Exit code 1 when there is a FAIL.
"""
import argparse
import re
import sys
from collections import Counter
from pathlib import Path

HAN = r"[\u4e00-\u9fff]"
YEAR = r"(?:19|20)\d{2}[a-z]?"
CAP = re.compile(r"^\s*(图|表|Fig\.|Figure|Table)\s*([A-Z]?\d+(?:[.\-]\d+)?)")
MENTION = re.compile(r"(图|表|Figs?\.|Figures?|Tables?)\s*([A-Z]?\d+(?:[.\-]\d+)?)[a-z]?"
                     r"((?:\s*(?:[、,，和与及]|and|[–~～至])\s*(?:图|表)?\s*[A-Z]?\d+(?:[.\-]\d+)?[a-z]?)*)")

ZH_RULES = [
    ("口语词", r"(?<![首成])都(?![市江])|只是|只能|只需|很(?![可难少])|把|再用|再将|可以|非常|挺|蛮|搞|弄|啥|咱们|其实|"
              r"一下(?![降])|这么|那么|好多|有点|大家|我觉得"),
    ("绝对化", r"最为|最重要|最主要|最集中|最佳|最好|最显著|最先进|最有效|首次|首创|填补.{0,4}空白|国际领先|国内领先|"
              r"(?<!不)完全|绝对|毫无疑问|(?<!不)必然|充分证明|彻底"),
    ("防御式", r"仅供参考|仅作参考|仅可作为|仍需谨慎|需谨慎对待|尚不能证实|不足以说明|有待商榷|仅为初步|难以定论"),
    ("AI 味", r"不是[^。；]{1,30}而是|值得注意的是|值得一提的是|需要指出的是|至关重要|不可或缺|深入探讨|全面提升|赋能|助力|"
              r"彰显|扮演着?[^。]{0,10}角色|发挥着?重要作用|随着[^。]{1,20}的(?:不断|快速|飞速)?发展|进行(?:了)?(?:分析|研究|"
              r"讨论|计算|处理|对比|比较|统计)|——"),
]
EN_RULES = [
    ("contraction", r"\b(?:don't|doesn't|can't|won't|isn't|aren't|it's|that's|we're|didn't|wasn't)\b"),
    ("AI-style word", r"\b(?:delve[sd]?|pivotal|crucial|underscores?|showcases?|intricate|tapestry|realm|meticulous(?:ly)?|"
                      r"seamless(?:ly)?|leverag(?:e|es|ed|ing)|harness(?:es|ed|ing)?|groundbreaking|game-changer|"
                      r"plays? an? (?:crucial|vital|pivotal|key) role|it is worth noting|in the realm of|a testament to)\b"),
    ("stacked hedge", r"\b(?:may potentially|could possibly|might possibly|may perhaps|seems to suggest|appears to indicate)\b"),
    ("absolute claim", r"\b(?:prove[sd]?|for the first time|unprecedented|undoubtedly|clearly shows)\b"),
]
UNITS = r"(?:km|cm|mm|nm|μm|m|kg|mg|g|Hz|kHz|MHz|GHz|ms|s|min|Pa|kPa|MPa|GPa|K|°C|mL|L|W|kW|MW|V|mV|kV|A|mA|dB|km/s|m/s|J|kJ|MJ)"
CITE_GROUP = re.compile(r"[（(][^()（）]*" + YEAR + r"[^()（）]*[)）]")
NUM = re.compile(r"\d+(?:[.,]\d+)*(?:\s*(?:--|[–~～\-])\s*\d+(?:[.,]\d+)*)?")  # a range counts once
ABSTRACT = {"摘要", "摘　要", "中文摘要", "abstract"}
STATS = re.compile(r"[pP]\s*[<=≤]|检验|置信|统计|test|confidence|CI\b|t\(|F\(|χ|chi")


# ---------------------------------------------------------------- reading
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
    from report_md import XREF, REF_HEADINGS, number, parse
    blocks = parse(path.read_text(encoding="utf-8"))
    labels = number(blocks)
    zh = len(re.findall(HAN, path.read_text(encoding="utf-8"))) > 50
    names = {"fig": "图", "tab": "表", "eq": "式"} if zh else {"fig": "Fig. ", "tab": "Table ", "eq": "Eq. "}

    def sub(t):
        return XREF.sub(lambda m: f"{names[m[1]]}{labels.get(m[1] + ':' + m[2], '?')}", t)
    items, refs, where = [], False, ""
    for k, b in blocks:
        if k == "h":
            refs = b["text"].strip().lower() in REF_HEADINGS
            where = b["text"]
            items.append(("h", b["text"], where))
        elif k == "p":
            items.append(("ref" if refs else "p", sub(b["text"]), where))
        elif k in ("fig", "tab"):
            items.append(("cap", f"{names[k]}{b['num']}{'　' if zh else '. '}{sub(b['caption'])}", where))
    return items


def read_docx(path):
    from docx import Document
    items, refs, where = [], False, ""
    for p in Document(str(path)).paragraphs:
        t, style = p.text.strip(), p.style.name.lower()
        if not t:
            continue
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


def tex_source(path, seen=None):
    seen = seen or set()
    seen.add(path)
    s = re.sub(r"(?<!\\)%.*", "", path.read_text(encoding="utf-8"))

    def inc(m):
        p = (path.parent / m[1]).with_suffix(".tex") if not m[1].endswith(".tex") else path.parent / m[1]
        return tex_source(p, seen) if p.exists() and p not in seen else ""
    return re.sub(r"\\(?:input|include)\{([^}]+)\}", inc, s)


def read_tex(path):
    """Headings, paragraphs, captions and references of a LaTeX document.

    Floats are numbered in order of appearance per kind; \\ref{label} becomes the same number, so mentions and
    captions can be compared without compiling. \\cite keys are checked against \\bibitem keys (from the
    thebibliography environment or the .bbl that BibTeX writes)."""
    s = tex_source(path)
    s = s[s.find("\\begin{document}"):] if "\\begin{document}" in s else s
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
    return items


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


# ---------------------------------------------------------------- checks
class Report:
    def __init__(self):
        self.lines, self.fails = [], 0

    def add(self, level, code, where, msg):
        self.fails += level == "FAIL"
        self.lines.append(f"[{level}] {code} {('「' + where[:16] + '」') if where else ''} {msg}")


def ctx(text, m, n=14):
    return "…" + text[max(0, m.start() - n): m.end() + n].replace("\n", " ") + "…"


def check_language(items, lang, R, tex=False):
    for kind, t, w in items:
        if kind == "h":
            if re.search(r"[?？]$", t) or re.search(r"[。.]$", t):
                R.add("FAIL", "H1", w, f"heading is a question or sentence: {t}")
            if re.search(r"[，,、；;：:！!]", t):
                R.add("WARN", "H1", w, f"punctuation in heading: {t}")
            if lang == "zh" and len(t) > 25 or lang == "en" and len(t.split()) > 15:
                R.add("WARN", "H1", w, f"long heading: {t}")
            continue
        if kind not in ("p", "cap"):
            continue
        if lang == "zh":
            for m in re.finditer(rf"{HAN}[\"']|[\"']{HAN}", t):
                R.add("FAIL", "Z1", w, f"straight quote in Chinese text {ctx(t, m)} → “ ” ‘ ’")
            bare = CITE_GROUP.sub(lambda m: "（" + "x" * (len(m[0]) - 2) + "）", t)
            bare = re.sub(r"(?<=式)\s*\([\w.\-]+\)", lambda m: "x" * len(m[0]), bare)  # 式(2.1) is the usual form
            for m in re.finditer(rf"{HAN}[,;:?!(]|[)]{HAN}", bare):
                R.add("WARN", "Z1", w, f"half-width punctuation {ctx(t, m, 6)}")
            for name, pat in ZH_RULES:
                for m in re.finditer(pat, t):
                    R.add("WARN", "Z2", w, f"{name}「{m[0]}」{ctx(t, m)}")
            if not tex:  # Word and Markdown: Word adds the CJK–Latin gap itself, a typed space doubles it
                for m in re.finditer(rf"{HAN} +[\dA-Za-z$]|[\dA-Za-z%$] +{HAN}", t):
                    R.add("WARN", "Z3", w, f"space between Chinese and Latin/digits {ctx(t, m, 6)}")
            for m in re.finditer(rf"(?<![A-Za-z0-9.])\d+(?:\.\d+)?({UNITS})(?![A-Za-z0-9])", t):
                R.add("WARN", "Z3", w, f"number and unit without a space {ctx(t, m, 6)}")
        else:
            for name, pat in EN_RULES:
                for m in re.finditer(pat, t, re.I):
                    R.add("WARN", "E1", w, f"{name} '{m[0]}' {ctx(t, m)}")
        for m in re.finditer(r"显著|significant(?:ly)?", t):
            near = t[max(0, m.start() - 120): m.end() + 120]
            if not STATS.search(near):
                R.add("WARN", "S1", w, f"「{m[0]}」without a statistical test nearby {ctx(t, m)}")
        if kind == "cap" and lang == "zh" and t.rstrip().endswith("。"):
            R.add("WARN", "F2", w, f"Chinese caption ends with 。: {t[:30]}")
        if kind == "p" and re.match(r"^(资料来源|数据来源|来源)[：:]", t):
            R.add("WARN", "F2", w, f"separate source line; put the citation in the caption: {t[:30]}")


def numbers(t):
    """Numeric values a reader has to take in: not citations, cross-references, list markers, years or maths."""
    t = re.sub(r"(?<!\\)\$[^$]*\$", " ", t)
    t = CITE_GROUP.sub(" ", t)
    t = re.sub(r"\[\d+(?:\s*[,，\-–]\s*\d+)*\]", " ", t)
    t = MENTION.sub(" ", t)
    t = re.sub(r"(?:式|Eq\.?|Equation)\s*[（(][\w.\-]+[)）]|第\s*\d+\s*[章节部分条项]|\d+(?:\.\d+)*\s*节|"
               r"(?:Section|Chapter|Sect\.)\s*\d+(?:\.\d+)*|[（(]\d+[)）]|^\s*\d+[.、]\s|"
               r"(?:19|20)\d{2}\s*年(?:\s*\d{1,2}\s*月)?(?:\s*\d{1,2}\s*日)?|\b(?:19|20)\d{2}\b", " ", t)
    return NUM.findall(t)


def check_numbers(items, R, limit):
    for kind, t, w in items:
        if kind == "p" and len(found := numbers(t)) > limit:
            R.add("WARN", "N1", w, f"{len(found)} numeric values in one paragraph ({', '.join(found[:6])}…): "
                  f"{t[:24]}…")


def abstract_stats(items, lang):
    """(length, keyword count) of the first abstract, or None."""
    for i, (k, t, _) in enumerate(items):
        if k == "h" and t.strip().lower() in ABSTRACT:
            body, kw = [], 0
            for k2, t2, _ in items[i + 1:]:
                if k2 == "h":
                    break
                if m := re.match(r"^\**\s*(关键词|关键字|Key\s*words)\s*[：:]\**\s*(.*)", t2, re.I):
                    kw = len([x for x in re.split(r"[，,；;]", m[2].replace("*", "")) if x.strip()])
                elif k2 == "p":
                    body.append(t2)
            text = " ".join(body)
            n = len(re.findall(HAN, text)) if lang == "zh" else len(text.split())
            return n, kw
    return None


def ref_key(entry):
    """(first-author surname, year) of a reference-list entry."""
    e = re.sub(r"^\s*\[\d+\]\s*", "", entry)
    year = re.search(rf"(?<=[,，(（]\s){YEAR}|(?<=[,，(（]){YEAR}", e) or re.search(YEAR, e)
    head = re.split(r"[,，.．]", e, maxsplit=1)[0].strip()
    if re.match(HAN, head):
        name = head
    else:
        toks = head.split()
        keep = [x for x in toks if not re.fullmatch(r"[A-Z]{1,3}|[A-Z]\.?(-?[A-Z]\.?)*", x)] or toks[:1]
        name = " ".join(keep)
    return name, year[0] if year else ""


def citations(text):
    """Author–year citations in a paragraph: [(author text, year)]."""
    text, out = text.replace("\xa0", " "), []
    for grp in re.finditer(r"[（(]([^()（）]*?" + YEAR + r"[^()（）]*)[)）]", text):
        before = text[max(0, grp.start() - 40): grp.start()]
        for part in re.split(r"[;；]", grp[1]):
            part = re.split(r"[，,]?\s*(?:转引自|引自|as cited in|cited in)\s*", part)[-1]  # secondary: count the source read
            years = re.findall(YEAR, part)
            auth = re.split(YEAR, part)[0].strip(" ,，")
            if not auth:  # narrative: Smith et al. (2020) / 王悦等（2022）
                m = re.search(r"([A-Z][\w'’\-]+(?:\s*(?:and|&|和|与)\s*[A-Z][\w'’\-]+)?(?:\s*(?:et al\.|等))?|"
                              rf"{HAN}{{2,6}}(?:等|和{HAN}{{2,4}})?)\s*$", before)
                auth = m[1] if m else ""
            out += [(auth, y) for y in years if auth]
    return out


def check_etal(items, lang, R):
    """Chinese text: Western authors as "Smith 等" or "Smith et al." — either, but one form throughout."""
    text = " ".join(t for k, t, _ in items if k in ("p", "cap"))
    deng = re.findall(r"[A-Z][a-zA-Z\-]+\s*等", text)
    etal = re.findall(r"[A-Z][a-zA-Z\-]+\s+et al\.", text)
    if lang == "zh" and deng and etal:
        R.add("WARN", "C2", "", f"Western authors written both ways: {len(deng)} × 「{deng[0]}」 and {len(etal)} × "
              f"「{etal[0]}」; keep one form")


def check_citations(items, R):
    keys, cites = [t for k, t, _ in items if k == "bibkey"], [(t, w) for k, t, w in items if k == "cite"]
    if keys or cites:  # LaTeX: compare \\cite keys with \\bibitem keys
        for key, w in cites:
            if key not in keys:
                R.add("FAIL", "C1", w, f"\\cite{{{key}}} has no \\bibitem (run BibTeX, or add the entry)")
        for key in sorted(set(keys) - {c for c, _ in cites}):
            R.add("FAIL", "C1", "", f"reference {key} is never cited")
        return
    refs = [t for k, t, _ in items if k == "ref"]
    body = [(t, w) for k, t, w in items if k in ("p", "cap")]
    if not refs:
        return
    numbered = all(re.match(r"^\s*\[\d+\]", r) for r in refs)
    if numbered and any(re.search(r"\[\d+(?:\s*[,，\-–]\s*\d+)*\]", t) for t, _ in body):
        nums = {int(re.match(r"^\s*\[(\d+)\]", r)[1]) for r in refs}
        order = []
        for t, w in body:
            for m in re.finditer(r"\[(\d+(?:\s*[,，\-–]\s*\d+)*)\]", t):
                for part in re.split(r"\s*[,，]\s*", m[1]):
                    r = re.fullmatch(r"(\d+)\s*[\-–]\s*(\d+)", part)
                    for n in range(int(r[1]), int(r[2]) + 1) if r else [int(part)]:
                        if n not in nums:
                            R.add("FAIL", "C1", w, f"[{n}] cited but not in the reference list")
                        if n not in order:
                            order.append(n)
        for n in sorted(nums - set(order)):
            R.add("FAIL", "C1", "", f"reference [{n}] is never cited")
        if order != sorted(order):
            R.add("FAIL", "C1", "", f"numeric citations not numbered in order of first citation: {order[:12]}")
        return
    keys = [ref_key(r) for r in refs]
    cited = set()
    for t, w in body:
        for auth, year in citations(t):
            hits = [i for i, (name, y) in enumerate(keys) if y == year and name and
                    (name.lower() in auth.lower() or auth.lower().split()[0] in name.lower())]
            if not hits:
                R.add("FAIL", "C1", w, f"citation ({auth}, {year}) has no reference-list entry")
            cited.update(hits)
    for i, (name, year) in enumerate(keys):
        if i not in cited:
            R.add("FAIL", "C1", "", f"reference never cited: {name} {year}")
    dup = [k for k, n in Counter(keys).items() if n > 1]
    for name, year in dup:
        R.add("WARN", "C1", "", f"two entries {name} {year}: add a/b to the years")


def check_floats(items, R):
    seen = {}
    for i, (k, t, w) in enumerate(items):
        if k == "cap" and (m := CAP.match(t)):
            kind = "fig" if m[1] in ("图", "Fig.", "Figure") else "tab"
            seen.setdefault(kind, []).append((m[2], i, w))
    mentions = {}
    for i, (k, t, w) in enumerate(items):
        if k != "p":
            continue
        for m in MENTION.finditer(t):
            kind, nums = mentioned(m)
            for n in nums:
                mentions.setdefault((kind, n), i)
    for kind, caps in seen.items():
        label = "figure" if kind == "fig" else "table"
        prev = None
        for num, i, w in caps:
            if prev and not later(prev, num):
                R.add("FAIL", "F2", w, f"{label} {num} follows {prev}: numbering out of order")
            prev = num
            if (kind, num) not in mentions:
                R.add("FAIL", "F1", w, f"{label} {num} is never mentioned in the text")
            elif mentions[(kind, num)] > i:
                R.add("FAIL", "F1", w, f"{label} {num} appears before the text first mentions it")


def check_visuals(items, lang, R, plain):
    caps = [CAP.match(t) for k, t, _ in items if k == "cap"]
    for kind, name in (("图F", "figure"), ("表T", "table")):
        if not any(m and m[1][0] in kind for m in caps):
            R.add("FAIL", "F3", "", f"no {name} in the report: support the text with figures and tables")
    limit = plain if lang == "zh" else plain // 2
    run, start, skip = 0, "", False
    for k, t, w in items:
        if k == "h":
            skip = t.strip().lower() in ABSTRACT
        elif k == "cap":
            run = 0
        elif k == "p" and not skip:
            start = w if run == 0 else start
            run += len(re.findall(HAN, t)) if lang == "zh" else len(t.split())
            if run > limit:
                unit = "characters" if lang == "zh" else "words"
                R.add("WARN", "F3", start, f"more than {limit} {unit} of text in a row without a figure or table")
                run = -10 ** 9  # report each stretch once


def mentioned(m):
    """('fig' or 'tab', numbers) of a MENTION match: 图 2.1、2.3 → 2.1, 2.3; 图 2.1–2.4 → 2.1 … 2.4."""
    nums = [m[2]] + re.findall(r"[A-Z]?\d+(?:[.\-]\d+)?", m[3] or "")
    if m[3] and re.search(r"[–~～至]", m[3]) and len(nums) == 2:
        nums = expand(*nums)
    return ("fig" if m[1][0] in "图F" else "tab"), nums


def expand(a, b):
    """图 2.1–2.4 → 2.1, 2.2, 2.3, 2.4."""
    ha, _, ta = a.rpartition(".")
    hb, _, tb = b.rpartition(".")
    if hb != ha or not (ta.isdigit() and tb.isdigit()):
        return [a, b]
    return [f"{ha}.{k}" if ha else str(k) for k in range(int(ta), int(tb) + 1)]


def later(a, b):
    pa = [int(x) if x.isdigit() else ord(x) for x in re.split(r"[.\-]", a)]
    pb = [int(x) if x.isdigit() else ord(x) for x in re.split(r"[.\-]", b)]
    return pb > pa


def check_tex_log(path, R):
    log = path.with_suffix(".log")
    if not log.exists():
        return
    s = log.read_text(errors="ignore")
    for m in re.finditer(r"(Citation|Reference) [`']([^']+)' on page (\d+) undefined", s):
        R.add("FAIL", "C1" if m[1] == "Citation" else "F1", "", f"{m[1].lower()} '{m[2]}' undefined (page {m[3]})")
    if "\\nocite{*}" in tex_source(path):
        R.add("WARN", "C1", "", "\\nocite{*} lists uncited entries")


def count_words(items):
    text = " ".join(t for k, t, _ in items if k in ("p", "h"))
    return len(re.findall(HAN, text)), len(re.findall(r"[A-Za-z]+(?:['’-][A-Za-z]+)*", text))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file")
    ap.add_argument("--lang", choices=["zh", "en"])
    ap.add_argument("--plain", type=int, default=2000,
                    help="Chinese characters of text allowed in a row without a figure or table (English: half, in words)")
    ap.add_argument("--max-numbers", type=int, default=5, help="numeric values allowed per paragraph")
    a = ap.parse_args()
    path = Path(a.file).resolve()
    items = read(path)
    han, words = count_words(items)
    lang = a.lang or ("zh" if han > words else "en")
    R = Report()
    check_language(items, lang, R, tex=path.suffix == ".tex")
    check_etal(items, lang, R)
    check_citations(items, R)
    check_floats(items, R)
    check_visuals(items, lang, R, a.plain)
    check_numbers(items, R, a.max_numbers)
    if path.suffix == ".tex":
        check_tex_log(path, R)
    print("\n".join(R.lines))
    refs = sum(k in ("ref", "bibkey") for k, _, _ in items)
    nums = sum(len(numbers(t)) for k, t, _ in items if k == "p")
    size = han if lang == "zh" else words * 5
    extra = f"{nums * 1000 / size:.1f} numeric values per 1000 {'characters' if lang == 'zh' else 'letters'}" \
        if size else ""
    if ab := abstract_stats(items, lang):
        extra += f"; abstract {ab[0]} {'characters' if lang == 'zh' else 'words'}, {ab[1]} keywords"
    print(f"\n{path.name}: {han} Chinese characters, {words} English words in the text, {refs} references; {extra}; "
          f"{R.fails} FAIL, {len(R.lines) - R.fails} WARN")
    sys.exit(1 if R.fails else 0)


if __name__ == "__main__":
    main()
