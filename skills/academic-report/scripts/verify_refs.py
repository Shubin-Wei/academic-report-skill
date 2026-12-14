#!/usr/bin/env python3
"""verify_refs.py: check a reference list against Crossref.

    python verify_refs.py report.md            # the entries under 参考文献 / References
    python verify_refs.py refs.txt             # one entry per line
    python verify_refs.py refs.bib             # BibTeX entries
    python verify_refs.py report.md --out $WORKDIR   # also write the table <name>_refcheck.md there

For each entry with a DOI it fetches the Crossref record and compares year, first-author surname and title;
entries without a DOI are searched by title and the best match is shown so the DOI can be added.
Chinese-language papers are often missing from Crossref: check those on the journal site or CNKI.
Results go to stdout (and with --out to a table in that folder, never next to the report). Needs network access.
"""
import json
import re
import sys
import time
import urllib.parse
import urllib.request
from difflib import SequenceMatcher
from pathlib import Path

API = "https://api.crossref.org/works"
HEADERS = {"User-Agent": "academic-report-skill/1.0 (reference checker)"}
DOI = re.compile(r"10\.\d{4,9}/[^\s,;，；]+")


def entries(path):
    text = path.read_text(encoding="utf-8")
    if path.suffix == ".bib":
        out = []
        for m in re.finditer(r"@\w+\{[^,]+,(.*?)\n\}", text, re.S):
            f = dict((k.lower(), v.strip("{} \n")) for k, v in re.findall(r"(\w+)\s*=\s*[{\"](.*?)[}\"],?\s*\n", m[1], re.S))
            out.append(f"{f.get('author', '')}, {f.get('year', '')}. {f.get('title', '')}. "
                       f"{f.get('journal', '')}. DOI: {f.get('doi', '')}")
        return out
    if path.suffix == ".md":
        m = re.search(r"^#\s*(参考文献|References)[^\n]*\n(.*?)(?=^#\s|\Z)", text, re.M | re.S)
        text = m[2] if m else ""
        return [e.strip() for e in re.split(r"\n\s*\n", text) if e.strip()]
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
    return re.sub(r"[^a-z0-9一-鿿]", "", (s or "").lower())


def check(entry):
    doi = DOI.search(entry)
    title = title_of(entry)
    try:
        if doi:
            rec = get(f"{API}/{urllib.parse.quote(doi[0].rstrip('.'))}")
        else:
            q = urllib.parse.urlencode({"query.bibliographic": entry[:300], "rows": 1})
            items = get(f"{API}?{q}")["items"]
            rec = items[0] if items else None
    except Exception as exc:  # network errors, unknown DOI
        return "ERROR", f"{type(exc).__name__}: {exc}"
    if not rec:
        return "NOT FOUND", "no Crossref match; check by hand"
    rt = (rec.get("title") or [""])[0]
    ry = str((rec.get("issued", {}).get("date-parts") or [[None]])[0][0])
    ra = (rec.get("author") or [{}])[0].get("family", "")
    sim = SequenceMatcher(None, norm(title), norm(rt)).ratio()
    problems = []
    if ry not in entry:
        problems.append(f"year {ry}")
    if ra and norm(ra) not in norm(entry):
        problems.append(f"first author {ra}")
    if sim < 0.85:
        problems.append(f"title “{rt}”")
    detail = f"{ra} {ry}. {rt}. {(rec.get('container-title') or [''])[0]}. DOI {rec.get('DOI')}"
    if not doi:
        return ("MATCH? " if sim >= 0.85 else "UNSURE ") + "(no DOI in entry)", detail
    return ("OK", detail) if not problems else ("CHECK " + ", ".join(problems), detail)


def main():
    args = sys.argv[1:]
    out_dir = None
    if "--out" in args:
        k = args.index("--out")
        out_dir, args = Path(args[k + 1]), args[:k] + args[k + 2:]
    if len(args) != 1:
        sys.exit(__doc__)
    path = Path(args[0])
    rows = []
    for i, e in enumerate(entries(path), 1):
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
