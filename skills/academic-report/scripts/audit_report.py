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
  C3 numeric citations: a [n] in the text that is not superscript, or a number used as a sentence element
     ("文献 [1] 指出", "in [1]") (FAIL); --inline-numeric when the target journal prints [1] on the line (IEEE)
  C4 a reference-list entry that does not end with a full stop (GB/T 7714, APA; an entry ending in a DOI or
     URL is left alone) (WARN)
  C2 Chinese text mixing "Smith 等" and "Smith et al." (WARN)
  F1 every figure and table is mentioned in the text and first mentioned before it appears (FAIL)
  F3 unresolved cross-references such as 图?, Fig. ?, 式? or Eq. ? (FAIL)
  F4 diagrams drawn by the writer: TikZ pictures without data axes, Mermaid/Graphviz/PlantUML blocks, Word
     shapes and SmartArt (FAIL): use a figure from the literature or the user, or a table
  I1 LaTeX \\input/\\include/\\subfile outside the project root (FAIL) or non-UTF-8 encoding fallback (WARN)
  B1 (--blind / --blind-names) double-blind anonymization check: author/supervisor names, non-empty
     acknowledgements, grant numbers, personal repo URLs (FAIL); self-identifying phrases (WARN)
  F2 captions: numbering in order (FAIL); Chinese caption ending in 。, separate 资料来源 lines (WARN)
  H1 headings: questions or full stops (FAIL); other punctuation, longer than 25 characters / 15 words (WARN)
  N1 a paragraph carrying more than --max-numbers numeric values (WARN): describe the pattern in words and
     keep the key numbers; lists of values belong in a table (citations, figure/equation/section numbers,
     years and inline maths are not counted)
  Z1 Chinese quotes: straight "" '' or LaTeX `` '' (FAIL); unpaired or reversed “ ” (FAIL); in Word, “ ” ‘ ’
     set in a Western font, which prints them as narrow English quotes (FAIL); 「」, ‘ ’ as outer quotes, half-width
     ,;:?!() between Chinese characters (WARN)
  Z2 colloquial words, absolute claims, defensive hedges (WARN, with context)
  Z4 the four AI-style traits: empty safe words, symmetric build-up, over-smooth prose (linking words opening
     paragraph after paragraph), assistant voice (WARN, with context)
  Z5 labels: an English name or abbreviation glossed in brackets again after its first use, the abstract and the
     body counted apart (FAIL); a short phrase in quotes with no citation in its paragraph, or quoted again, and
     Chinese words joined by a dash (温度—距离关系) (WARN): describe the thing or use the field's cited term
  G1 giveaways, text that shows at a glance the writer did not write it (FAIL): chat residue ("根据您提供的",
     "以下是修改后的", "as an AI", "let me know"), placeholders ("[此处插入图]", "XX大学", "TODO"), emoji, and
     Markdown marks left in Word or LaTeX text (**, #, ```)
  Z3 number and unit without a space, e.g. 5km; in Word/Markdown, a typed space between Chinese and Latin
     letters or digits (WARN; Word inserts that gap itself)
  S1 "显著/significant" with no statistical test nearby (WARN)
  E1 English: contractions, stacked hedges, absolute claims, full-width punctuation (WARN)
  E2 English: the same four AI-style traits as Z4 (WARN)
  E3 English labels: an acronym defined again (FAIL); scare quotes as in Z5, chains of three or more hyphenated
     words (noise-source-dependent; signal-to-noise and other function-word links are left alone) (WARN)
The summary line also gives the abstract length and keyword count when there is an abstract, and the
numeric values per 1000 characters of text.
Exit code 1 when there is a FAIL.
"""
import argparse
import json
import re
import sys
from collections import Counter
from pathlib import Path

from audit_language import ABSTRACT, CITE_GROUP, HAN, YEAR, check_language, ctx
from audit_read import CAP, read, tex_source

MENTION = re.compile(r"(图|表|Figs?\.|Figures?|Tables?)\s*([A-Z]?\d+(?:[.\-]\d+)?)[a-z]?"
                     r"((?:\s*(?:[、,，和与及]|and|[–~～至])\s*(?:图|表)?\s*[A-Z]?\d+(?:[.\-]\d+)?[a-z]?)*)")
NUM = re.compile(r"\d+(?:[.,]\d+)*(?:\s*(?:--|[–~～\-])\s*\d+(?:[.,]\d+)*)?")  # a range counts once


# ---------------------------------------------------------------- checks
class Report:
    def __init__(self):
        self.lines, self.records, self.fails = [], [], 0

    def add(self, level, code, where, msg):
        self.fails += level == "FAIL"
        self.records.append({"level": level, "code": code, "where": where, "message": msg})
        self.lines.append(f"[{level}] {code} {('「' + where[:16] + '」') if where else ''} {msg}")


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


def check_marks(items, lang, R, inline):
    """C3 superscript numeric citations, F4 diagrams drawn by the writer, Z1 quotes in a Western font (Word)."""
    for kind, t, w in items:
        if kind == "drawn":
            R.add("FAIL", "F4", w, f"diagram drawn by the writer ({t[:40]}): use a figure from the literature or "
                  "the user, or a table")
        elif kind == "include_outside":
            R.add("FAIL", "I1", w, f"LaTeX include outside project root (blocked): {t}")
        elif kind == "encoding":
            R.add("WARN", "I1", w, t)
        elif kind == "qfont" and lang == "zh":
            R.add("FAIL", "Z1", w, f"Chinese quotes in a Western font print as English quotes: {t} → a Chinese font")
    refs = [t for k, t, _ in items if k == "ref"]
    numeric = any(k == "numeric" for k, _, _ in items) or bool(refs) and all(re.match(r"^\s*\[\d+\]", r) for r in refs)
    if not numeric or inline:
        return
    for kind, t, w in items:
        if kind == "plaincite":
            R.add("FAIL", "C3", w, f"numeric citation not superscript: {t}")
        elif kind == "p":
            pat = r"(?:文献|见|如|据)\s*\[(?:\d|cite)" if lang == "zh" else \
                r"\b(?:[Rr]efs?\.|[Rr]eferences?|[Ii]n|[Ss]ee|[Bb]y)\s*\[(?:\d|cite)"
            for m in re.finditer(pat, t):
                R.add("FAIL", "C3", w, f"citation number used as a word {ctx(t, m)}: write the author and a "
                      "superscript number")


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
    for k, t, w in items:
        if k == "p":
            for m in re.finditer(r"(?:图|表|式|Fig\.|Figure|Table|Eq\.)\s*\?", t):
                R.add("FAIL", "F3", w, f"unresolved cross-reference「{m[0]}」: check the label name")


def check_ref_ends(items, R):
    for k, t, w in items:
        e = t.strip()
        if k == "ref" and e and not e.endswith((".", "．")) and not re.search(r"(doi\.org/|https?://)\S+$", e, re.I):
            R.add("WARN", "C4", w, f"reference entry does not end with a full stop: …{e[-30:]}")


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


BLIND_ID = re.compile(
    r"(?:作者|姓名|学号|指导教师|导师|通讯作者|Author|Supervisor|Advisor|Student\s*ID)\s*[：:]\s*\S+",
    re.I,
)
BLIND_GRANT = re.compile(
    r"(?:国家自然科学基金|国家重点研发计划|基金项目|项目编号|资助编号|Grant\s+No\.?|Funded\s+by|supported\s+by\s+grant)[^。.\n]{0,40}\d{4,}",
    re.I,
)
BLIND_REPO = re.compile(r"https?://(?:github\.com|gitlab\.com|gitee\.com)/[A-Za-z0-9_.\-]+", re.I)
BLIND_SELF = re.compile(
    r"(?:笔者|本课题组|本实验室|我们前期|我们先前|\bour\s+previous\s+(?:work|study|paper)\b|\bin\s+our\s+earlier\s+work\b)",
    re.I,
)


def check_blind(items, R, names=()):
    """B1: double-blind anonymization check for theses and peer-review manuscripts."""
    ack_reported = False
    for kind, t, w in items:
        if kind not in ("h", "p", "cap", "ref"):
            continue
        if kind == "p" and w and re.search(r"致谢|鸣谢|acknowledg", w, re.I) and not ack_reported:
            R.add("FAIL", "B1", w, "non-empty acknowledgements section in blind-review mode")
            ack_reported = True
        for name in names:
            if name and name in t:
                R.add("FAIL", "B1", w, f"blind-review name leak「{name}」")
        if m := BLIND_ID.search(t):
            R.add("FAIL", "B1", w, f"identity field「{m[0][:30]}」in blind-review mode")
        if m := BLIND_GRANT.search(t):
            R.add("FAIL", "B1", w, f"funding/grant number「{m[0][:40]}」in blind-review mode")
        if m := BLIND_REPO.search(t):
            R.add("FAIL", "B1", w, f"personal/repo URL「{m[0]}」in blind-review mode")
        if m := BLIND_SELF.search(t):
            R.add("WARN", "B1", w, f"self-identifying phrase「{m[0]}」in blind-review mode")


def count_words(items):
    text = " ".join(t for k, t, _ in items if k in ("p", "h"))
    return len(re.findall(HAN, text)), len(re.findall(r"[A-Za-z]+(?:['’-][A-Za-z]+)*", text))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file")
    ap.add_argument("--lang", choices=["zh", "en"])
    ap.add_argument("--max-numbers", type=int, default=5, help="numeric values allowed per paragraph")
    ap.add_argument("--inline-numeric", action="store_true",
                    help="the target journal prints numeric citations on the line, e.g. IEEE [1]")
    ap.add_argument("--blind", action="store_true", help="check for double-blind anonymization leaks (B1)")
    ap.add_argument("--blind-names", default="",
                    help="comma-separated author/supervisor/lab names to flag (implies --blind)")
    ap.add_argument("--json", action="store_true", help="output findings as machine-readable JSON")
    a = ap.parse_args()
    path = Path(a.file).resolve()
    items = read(path)
    han, words = count_words(items)
    lang = a.lang or ("zh" if han > words else "en")
    R = Report()
    check_language(items, lang, R, tex=path.suffix == ".tex", md=path.suffix == ".md")
    check_etal(items, lang, R)
    check_citations(items, R)
    check_marks(items, lang, R, a.inline_numeric)
    check_floats(items, R)
    check_ref_ends(items, R)
    check_numbers(items, R, a.max_numbers)
    if a.blind or a.blind_names:
        names = [n.strip() for n in re.split(r"[,，;；]", a.blind_names) if n.strip()]
        check_blind(items, R, names=names)
    if path.suffix == ".tex":
        check_tex_log(path, R)
    refs = sum(k in ("ref", "bibkey") for k, _, _ in items)
    nums = sum(len(numbers(t)) for k, t, _ in items if k == "p")
    size = han if lang == "zh" else words * 5
    ab = abstract_stats(items, lang)
    if a.json:
        payload = {
            "file": path.name,
            "lang": lang,
            "status": "fail" if R.fails else ("warn" if R.records else "pass"),
            "fail_count": R.fails,
            "warn_count": len(R.records) - R.fails,
            "stats": {
                "chinese_characters": han,
                "english_words": words,
                "references": refs,
                "numeric_values_per_1000": round(nums * 1000 / size, 1) if size else 0.0,
                "abstract_length": ab[0] if ab else None,
                "keyword_count": ab[1] if ab else None,
            },
            "findings": R.records,
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        sys.exit(1 if R.fails else 0)
    print("\n".join(R.lines))
    extra = f"{nums * 1000 / size:.1f} numeric values per 1000 {'characters' if lang == 'zh' else 'letters'}" \
        if size else ""
    if ab:
        extra += f"; abstract {ab[0]} {'characters' if lang == 'zh' else 'words'}, {ab[1]} keywords"
    print(f"\n{path.name}: {han} Chinese characters, {words} English words in the text, {refs} references; {extra}; "
          f"{R.fails} FAIL, {len(R.lines) - R.fails} WARN")
    sys.exit(1 if R.fails else 0)


if __name__ == "__main__":
    main()
