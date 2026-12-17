#!/usr/bin/env python3
"""verify_refs.py: check a reference list against Crossref (with OpenAlex fallback).

    python verify_refs.py report.md            # the entries under 参考文献 / References
    python verify_refs.py report.md --preview  # inspect extracted entries offline
    python verify_refs.py report.docx          # Word reference list (requires python-docx)
    python verify_refs.py refs.txt             # one entry per line
    python verify_refs.py refs.bib             # BibTeX entries
    python verify_refs.py report.md --json     # machine-readable JSON output
    python verify_refs.py report.md --out $WORKDIR   # also write the table <name>_refcheck.md there

For each entry with a DOI it fetches the Crossref record (falling back to OpenAlex on miss/error unless
--no-openalex is passed) and compares year, first-author surname and title, plus retraction status;
entries without a DOI use the first 300 characters for a bibliographic search. Review candidates manually.
Chinese-language papers are often missing from Crossref/OpenAlex: check those on the journal site or CNKI.
Results go to stdout (and with --out to a table in that folder, never next to the report). Needs network access.
"""
import argparse
import json
import re
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from difflib import SequenceMatcher
from pathlib import Path

API = "https://api.crossref.org/works"
OPENALEX = "https://api.openalex.org/works"
HEADERS = {"User-Agent": "academic-skills/2.2 (reference checker)"}
DOI = re.compile(r"10\.\d{4,9}/[^\s,;，；。<>]+")
REFS = re.compile(r"^ {0,3}#{1,6}[ \t]*(?:参考文献|References)[ \t]*(?:\{[^}\n]*\})?[ \t]*$", re.I | re.M)
FENCE = re.compile(r"^ {0,3}(`{3,}|~{3,})(.*)$")
# Common BibTeX fields, including protected capitalisation inside titles and bare years.
BIB_FIELD = re.compile(r'(\w+)\s*=\s*(\{(?:[^{}]|\{[^{}]*\})*\}|"(?:[^"\\]|\\.)*"|\d+)', re.S)


def bibliography_text(text):
    """Find the Markdown bibliography outside comments and fenced examples."""
    text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
    visible = []
    fence = ""
    for line in text.splitlines():
        match = FENCE.match(line)
        if fence:
            if match and match[1].startswith(fence) and not match[2].strip():
                fence = ""
            continue
        if match and (match[1][0] == "~" or "`" not in match[2]):
            fence = match[1]
            visible.append("")
            continue
        visible.append(line)
    text = "\n".join(visible)
    heading = REFS.search(text)
    if not heading:
        return ""
    return re.split(r"^ {0,3}#", text[heading.end():], maxsplit=1, flags=re.M)[0]


def entries(path):
    suf = path.suffix.lower()
    if suf == ".docx":
        try:
            from docx import Document
        except ImportError:
            raise SystemExit("Reading .docx references requires python-docx (`pip install python-docx`).")
        doc = Document(str(path))
        in_refs, out = False, []
        for p in doc.paragraphs:
            t = " ".join(p.text.split())
            if not t:
                continue
            sname = (p.style.name or "").lower()
            is_heading = sname.startswith("heading") or sname.startswith("标题")
            if is_heading:
                clean_h = re.sub(r"^[\d.\s　]+", "", t).lower()
                if clean_h in ("参考文献", "references"):
                    in_refs = True
                    continue
                if in_refs:
                    break
            elif in_refs:
                out.append(t)
        return out
    text = path.read_text(encoding="utf-8")
    if suf == ".bib":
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
    if suf == ".md":
        section = bibliography_text(text)
        parts = re.split(r"\n\s*\n|\n(?=[ \t]*\[\d+\])", section)
        return [" ".join(e.split()) for e in parts if e.strip()]
    return [line.strip() for line in text.splitlines() if line.strip()]


def _fetch_json(url):
    req = urllib.request.Request(url, headers=HEADERS)
    for attempt in range(2):
        try:
            with urllib.request.urlopen(req, timeout=30) as r:
                return json.load(r)
        except urllib.error.HTTPError as exc:
            if attempt == 0 and exc.code in (429, 500, 502, 503, 504):
                time.sleep(1.0)
                continue
            raise


def get(url):
    return _fetch_json(url)["message"]


def get_openalex(url):
    return _fetch_json(url)


def title_of(entry):
    e = re.sub(r"^\s*\[\d+\]\s*", "", entry)
    m = re.search(r"\(\d{4}[a-z]?\)\.\s*(.+?)\.\s", e) or re.search(r"\d{4}[a-z]?\.\s*(.+?)\[[A-Z]", e) \
        or re.search(r"\.\s*(.+?)\[[A-Z]+\]", e) or re.search(r"\d{4}[a-z]?[.,]\s*(.+?)\.\s", e)
    return (m[1] if m else e[:150]).strip()


def norm(s):
    return re.sub(r"[^a-z0-9一-鿿]", "", unicodedata.normalize("NFKD", (s or "").lower()))


def _clean_doi(raw):
    key = raw.rstrip(".]）")
    if key.endswith(")") and key.count(")") > key.count("("):
        key = key[:-1]
    return key


def find_duplicates(refs):
    """Detect duplicate DOIs and near-duplicate normalized titles offline (1-based indices)."""
    dups = []
    seen_doi, seen_titles = {}, []
    for idx, entry in enumerate(refs, 1):
        doi_m = DOI.search(entry)
        if doi_m:
            d = _clean_doi(doi_m[0]).lower()
            if d in seen_doi:
                dups.append((seen_doi[d], idx, f"duplicate DOI {d}"))
            else:
                seen_doi[d] = idx
        nt = norm(title_of(entry))
        if len(nt) >= 12:
            for prev_idx, prev_nt in seen_titles:
                if SequenceMatcher(None, nt, prev_nt).ratio() >= 0.92:
                    dups.append((prev_idx, idx, "near-duplicate title"))
                    break
            seen_titles.append((idx, nt))
    return dups


def _crossref_retracted(rec):
    if str(rec.get("type", "")).lower() == "retraction":
        return True
    for upd in rec.get("update-to") or []:
        if "retract" in str(upd.get("type", "")).lower() or "retract" in str(upd.get("label", "")).lower():
            return True
    rel = rec.get("relation") or {}
    return bool(rel.get("is-retracted-by"))


def _openalex_norm(work):
    rt = work.get("title") or ""
    ry = str(work.get("publication_year") or "")
    ra = ""
    auths = work.get("authorships") or []
    if auths:
        disp = ((auths[0].get("author") or {}).get("display_name") or "").strip()
        if disp:
            ra = disp.split()[-1]
    venue = ((work.get("primary_location") or {}).get("source") or {}).get("display_name") or ""
    doi_url = work.get("doi") or ""
    doi_str = doi_url.replace("https://doi.org/", "").replace("http://doi.org/", "")
    return rt, ry, ra, venue, doi_str, bool(work.get("is_retracted"))


def _evaluate(entry, title, rt, ry, ra, venue, doi_str, has_doi, retracted):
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
    detail = f"{ra} {ry}. {rt}. {venue}. DOI {doi_str}"
    if retracted:
        return "RETRACTED", detail
    if not has_doi:
        return ("MATCH? " if not problems else "UNSURE ") + "(no DOI in entry)", detail
    return ("OK", detail) if not problems else ("CHECK " + ", ".join(problems), detail)


def check(entry, use_openalex=True):
    doi = DOI.search(entry)
    title = title_of(entry)
    rec, err = None, None
    try:
        if doi:
            key = _clean_doi(doi[0])
            rec = get(f"{API}/{urllib.parse.quote(key)}")
        else:
            q = urllib.parse.urlencode({"query.bibliographic": entry[:300], "rows": 1})
            items = get(f"{API}?{q}")["items"]
            rec = items[0] if items else None
    except Exception as exc:  # network errors, unknown DOI
        err = f"{type(exc).__name__}: {exc}"

    if rec:
        rt = (rec.get("title") or [""])[0]
        dates = (rec.get("issued", {}).get("date-parts") or [[]])[0]
        ry = str(dates[0]) if dates else ""
        ra = (rec.get("author") or [{}])[0].get("family") or ""
        venue = (rec.get("container-title") or [""])[0]
        return _evaluate(entry, title, rt, ry, ra, venue, rec.get("DOI") or "", bool(doi), _crossref_retracted(rec))

    if use_openalex:
        try:
            if doi:
                key = _clean_doi(doi[0])
                work = get_openalex(f"{OPENALEX}/https://doi.org/{urllib.parse.quote(key)}")
            else:
                q = urllib.parse.urlencode({"search": title[:200], "per-page": 1})
                results = (get_openalex(f"{OPENALEX}?{q}") or {}).get("results") or []
                work = results[0] if results else None
            if work and work.get("title"):
                rt, ry, ra, venue, doi_str, retracted = _openalex_norm(work)
                status, detail = _evaluate(entry, title, rt, ry, ra, venue, doi_str, bool(doi), retracted)
                return status, f"[OpenAlex] {detail}"
        except Exception as exc:
            if err is None:
                err = f"{type(exc).__name__}: {exc}"

    if err is not None:
        return "ERROR", err
    return "NOT FOUND", "no Crossref or OpenAlex match; check by hand"


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("path", type=Path)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--out", type=Path, help="directory for a Markdown table of results")
    mode.add_argument("--preview", action="store_true", help="list entries without network requests or writes")
    parser.add_argument("--no-openalex", action="store_true", help="disable OpenAlex fallback on Crossref miss")
    parser.add_argument("--json", action="store_true", help="output results as machine-readable JSON")
    args = parser.parse_args()
    path, out_dir = args.path, args.out
    if path.suffix.lower() not in (".md", ".txt", ".bib", ".docx"):
        parser.error("expected a .md report, .docx file, .txt reference list or .bib file")
    refs = entries(path)
    if not refs:
        parser.error("No references extracted. Check the References / 参考文献 heading or bibliography format.")
    dups = find_duplicates(refs)
    if args.preview:
        if args.json:
            payload = {
                "mode": "preview",
                "file": path.name,
                "count": len(refs),
                "entries": refs,
                "duplicates": [{"first": a, "second": b, "reason": r} for a, b, r in dups],
            }
            print(json.dumps(payload, ensure_ascii=False, indent=2))
            return
        for i, entry in enumerate(refs, 1):
            print(entry if re.match(r"^\[\d+\]", entry) else f"[{i}] {entry}")
        for a, b, reason in dups:
            print(f"WARN duplicate [{a}] & [{b}]: {reason}")
        noun = "entry" if len(refs) == 1 else "entries"
        print(f"{len(refs)} {noun} (offline preview, not verified)")
        return
    rows = []
    for i, e in enumerate(refs, 1):
        status, detail = check(e, use_openalex=not args.no_openalex)
        source = "openalex" if detail.startswith("[OpenAlex] ") else "crossref"
        rows.append((i, status, source, e, detail))
        if not args.json:
            print(f"[{i}] {status}\n    entry:    {e[:160]}\n    source:   {detail[:160]}")
        time.sleep(0.2)
    if args.json:
        payload = {
            "mode": "verify",
            "file": path.name,
            "count": len(rows),
            "ok_count": sum(r[1] == "OK" for r in rows),
            "retracted_count": sum(r[1] == "RETRACTED" for r in rows),
            "duplicates": [{"first": a, "second": b, "reason": r} for a, b, r in dups],
            "results": [
                {
                    "index": i,
                    "status": status,
                    "source": source,
                    "entry": e,
                    "detail": detail,
                    "retracted": status == "RETRACTED",
                }
                for i, status, source, e, detail in rows
            ],
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        for a, b, reason in dups:
            print(f"WARN duplicate [{a}] & [{b}]: {reason}")
        print(f"\n{sum(r[1] == 'OK' for r in rows)}/{len(rows)} OK")
    if out_dir:
        out_dir.mkdir(parents=True, exist_ok=True)
        out = out_dir / (path.stem + "_refcheck.md")
        with out.open("w", encoding="utf-8") as f:
            f.write("| # | status | entry | Crossref / OpenAlex |\n|---|---|---|---|\n")
            for i, status, _, e, detail in rows:
                f.write(f"| {i} | {status} | {e.replace('|', '/')} | {detail.replace('|', '/')} |\n")
        if not args.json:
            print(f"table in {out}")


if __name__ == "__main__":
    main()
