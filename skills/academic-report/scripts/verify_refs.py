#!/usr/bin/env python3
"""verify_refs.py: check a reference list against Crossref.

    python verify_refs.py report.md            # the entries under 参考文献 / References
    python verify_refs.py report.md --preview  # inspect extracted entries offline
    python verify_refs.py refs.txt             # one entry per line
    python verify_refs.py refs.bib             # BibTeX entries
    python verify_refs.py report.md --out $WORKDIR   # also write the table <name>_refcheck.md there

For each entry with a DOI it fetches the Crossref record and compares year, first-author surname and title;
entries without a DOI use the first 300 characters for a bibliographic search. Review candidates manually.
Chinese-language papers are often missing from Crossref: check those on the journal site or CNKI.
Results go to stdout (and with --out to a table in that folder, never next to the report). Needs network access.
"""
import argparse
import json
import re
import time
import unicodedata
import urllib.parse
import urllib.request
from difflib import SequenceMatcher
from pathlib import Path

API = "https://api.crossref.org/works"
HEADERS = {"User-Agent": "academic-skills/2.0 (reference checker)"}
DOI = re.compile(r"10\.\d{4,9}/[^\s,;，；。<>]+")
REFS = re.compile(r"^ {0,3}#{1,6}[ \t]*(?:参考文献|References)[ \t]*(?:\{[^}\n]*\})?[ \t]*$", re.I | re.M)
# Common BibTeX fields, including protected capitalisation inside titles and bare years.
BIB_FIELD = re.compile(r'(\w+)\s*=\s*(\{(?:[^{}]|\{[^{}]*\})*\}|"(?:[^"\\]|\\.)*"|\d+)', re.S)


def entries(path):
    text = path.read_text(encoding="utf-8")
    if path.suffix.lower() == ".bib":
        out = []
        for block in re.split(r"(?m)^[ \t]*@", text)[1:]:
            start = re.match(r"(\w+)\s*\{[^,{}]+,", block)
            if not start or start[1].lower() in ("comment", "preamble", "string"):
                continue
            f = {k.lower(): " ".join((v[1:-1] if v.startswith(("{", '"')) else v).split())
                 for k, v in BIB_FIELD.findall(block[start.end():])}
            source = f.get("journal") or f.get("booktitle") or f.get("publisher", "")
            entry = f"{f.get('author', '')}, {f.get('year', '')}. {f.get('title', '')}. {source}."
            out.append(entry + (f" DOI: {f['doi']}" if f.get("doi") else ""))
        return out
    if path.suffix.lower() == ".md":
        text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
        heading = REFS.search(text)
        if not heading:
            return []
        section = re.split(r"^ {0,3}#", text[heading.end():], maxsplit=1, flags=re.M)[0]
        parts = re.split(r"\n\s*\n|\n(?=[ \t]*\[\d+\])", section)
        return [" ".join(e.split()) for e in parts if e.strip()]
    return [line.strip() for line in text.splitlines() if line.strip()]


def get(url):
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=30) as r:
        return json.load(r)["message"]


def title_of(entry):
    e = re.sub(r"^\s*\[\d+\]\s*", "", entry)
    m = re.search(r"\(\d{4}[a-z]?\)\.\s*(.+?)\.\s", e) or re.search(r"\d{4}[a-z]?\.\s*(.+?)\[[A-Z]", e) \
        or re.search(r"\.\s*(.+?)\[[A-Z]+\]", e) or re.search(r"\d{4}[a-z]?[.,]\s*(.+?)\.\s", e)
    return (m[1] if m else e[:150]).strip()


def norm(s):
    return re.sub(r"[^a-z0-9一-鿿]", "", unicodedata.normalize("NFKD", (s or "").lower()))


def check(entry):
    doi = DOI.search(entry)
    title = title_of(entry)
    try:
        if doi:
            key = doi[0].rstrip(".]）")
            if key.endswith(")") and key.count(")") > key.count("("):
                key = key[:-1]
            rec = get(f"{API}/{urllib.parse.quote(key)}")
        else:
            q = urllib.parse.urlencode({"query.bibliographic": entry[:300], "rows": 1})
            items = get(f"{API}?{q}")["items"]
            rec = items[0] if items else None
    except Exception as exc:  # network errors, unknown DOI
        return "ERROR", f"{type(exc).__name__}: {exc}"
    if not rec:
        return "NOT FOUND", "no Crossref match; check by hand"
    rt = (rec.get("title") or [""])[0]
    dates = (rec.get("issued", {}).get("date-parts") or [[]])[0]
    ry = str(dates[0]) if dates else ""
    ra = (rec.get("author") or [{}])[0].get("family") or ""
    sim = SequenceMatcher(None, norm(title), norm(rt)).ratio()
    problems = []
    citation = DOI.sub("", entry)
    first = re.split(r"[,，;；]|\band\b|\.\s", re.sub(r"^\s*\[\d+\]\s*", "", citation), maxsplit=1)[0]
    if not ry or not re.search(rf"(?<!\d){re.escape(ry)}(?!\d)", citation):
        problems.append(f"year {ry or 'unknown'}")
    # Match whole surname tokens (Li should not match Lin), including multiword surnames.
    surname = " ".join(map(norm, ra.split()))
    author = " ".join(map(norm, first.split()))
    if not surname or f" {surname} " not in f" {author} ":
        problems.append(f"first author {ra or 'unknown'}")
    if not norm(rt) or sim < 0.85:
        problems.append(f"title “{rt}”")
    detail = f"{ra} {ry}. {rt}. {(rec.get('container-title') or [''])[0]}. DOI {rec.get('DOI')}"
    if not doi:
        return ("MATCH? " if not problems else "UNSURE ") + "(no DOI in entry)", detail
    return ("OK", detail) if not problems else ("CHECK " + ", ".join(problems), detail)


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("path", type=Path)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--out", type=Path, help="directory for a Markdown table of results")
    mode.add_argument("--preview", action="store_true", help="list entries without network requests or writes")
    args = parser.parse_args()
    path, out_dir = args.path, args.out
    if path.suffix.lower() not in (".md", ".txt", ".bib"):
        parser.error("expected a .md report, .txt reference list or .bib file")
    refs = entries(path)
    if not refs:
        parser.error("No references extracted. Check the References / 参考文献 heading or bibliography format.")
    if args.preview:
        for i, entry in enumerate(refs, 1):
            print(entry if re.match(r"^\[\d+\]", entry) else f"[{i}] {entry}")
        noun = "entry" if len(refs) == 1 else "entries"
        print(f"{len(refs)} {noun} (offline preview, not verified)")
        return
    rows = []
    for i, e in enumerate(refs, 1):
        status, detail = check(e)
        rows.append((i, status, e, detail))
        print(f"[{i}] {status}\n    entry:    {e[:160]}\n    crossref: {detail[:160]}")
        time.sleep(0.2)
    print(f"\n{sum(r[1] == 'OK' for r in rows)}/{len(rows)} OK")
    if out_dir:
        out_dir.mkdir(parents=True, exist_ok=True)
        out = out_dir / (path.stem + "_refcheck.md")
        with out.open("w", encoding="utf-8") as f:
            f.write("| # | status | entry | Crossref |\n|---|---|---|---|\n")
            for i, status, e, detail in rows:
                f.write(f"| {i} | {status} | {e.replace('|', '/')} | {detail.replace('|', '/')} |\n")
        print(f"table in {out}")


if __name__ == "__main__":
    main()
