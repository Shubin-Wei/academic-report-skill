"""report_md.py: read report.md (the Markdown dialect of build_docx.py) into numbered blocks.

Shared by build_docx.py and audit_report.py. Block kinds: h (heading), p (paragraph), fig, tab, eq, code, break,
fn (footnote text). A table holds one or more parts (blocks of a large table split over pages), each with head,
rows and align.
"""
import re

INLINE = re.compile(r"\*\*(.+?)\*\*|\*(.+?)\*|\^([^\s^]+?)\^|~([^\s~]+?)~|`(.+?)`|\$(.+?)\$")
XREF = re.compile(r"@(fig|tab|eq):([A-Za-z0-9_\-]+)")
REF_HEADINGS = {"参考文献", "references", "reference"}
FNREF = re.compile(r"\[\^([^\]\s]+)\]")  # footnote mark: 正文[^1]
FNDEF = re.compile(r"^\[\^([^\]\s]+)\]:\s*(.*)$")  # footnote text: [^1]: 注释内容


def parse(md):
    """Split report.md into blocks: (kind, data)."""
    blocks, lines, i = [], md.splitlines(), 0
    while i < len(lines):
        s = lines[i].strip()
        if s.startswith("<!--"):  # comment, possibly over several lines
            while "-->" not in lines[i]:
                i += 1
            i += 1
            continue
        if not s:
            i += 1
            continue
        if m := re.match(r"^(#{1,3})\s+(.*?)\s*(?:\{([^}]*)\})?$", s):
            blocks.append(("h", {"level": len(m[1]), "text": m[2], "attr": (m[3] or "").split()}))
        elif m := re.match(r"^!\[(.*)\]\((.+?)\)\s*(?:\{([^}]*)\})?$", s):
            blocks.append(("fig", {"caption": m[1], "path": m[2], **attrs(m[3])}))
        elif s.startswith("$$"):
            buf = [s]
            while not re.search(r"\$\$\s*(\{[^}]*\})?$", buf[-1]) or len(buf) == 1 and buf[0].count("$$") < 2:
                i += 1
                buf.append(lines[i].strip())
            m = re.match(r"^\$\$(.*)\$\$\s*(?:\{([^}]*)\})?$", " ".join(buf), re.S)
            blocks.append(("eq", {"tex": m[1].strip(), **attrs(m[2])}))
        elif m := re.match(r"^Table:\s*(.*?)\s*(?:\{([^}]*)\})?$", s):
            parts = []  # a pipe table with no Table: line of its own is the next block of this table
            while i + 1 < len(lines) and (lines[i + 1].strip().startswith("|") or parts and not lines[i + 1].strip()
                                          and next((t.strip() for t in lines[i + 1:] if t.strip()), "")[:1] == "|"):
                i += 1
                if not lines[i].strip():
                    continue
                if lines[i - 1].strip()[:1] != "|":
                    parts.append([])
                parts[-1].append([c.strip() for c in lines[i].strip().strip("|").split("|")])
            blocks.append(("tab", {"caption": m[1], "parts": [{"head": rows[0], "rows": rows[2:], "align": [
                "c" if c.startswith(":") and c.endswith(":") else "r" if c.endswith(":") else "l" for c in rows[1]]}
                for rows in parts], **attrs(m[2])}))
        elif m := FNDEF.match(s):
            blocks.append(("fn", {"id": m[1], "text": m[2]}))
        elif s.startswith("```"):
            buf = []
            while not lines[i + 1].strip().startswith("```"):
                i += 1
                buf.append(lines[i].rstrip())
            i += 1
            blocks.append(("code", {"text": "\n".join(buf)}))
        elif s == "\\newpage":
            blocks.append(("break", {}))
        else:
            buf = [s]
            while i + 1 < len(lines) and lines[i + 1].strip() and not re.match(r"^(#|!\[|\$\$|Table:|```|\\newpage)",
                                                                              lines[i + 1].strip()) \
                    and not FNDEF.match(lines[i + 1].strip()):
                i += 1
                buf.append(lines[i].strip())
            sep = "" if re.search(r"[一-鿿，。；：、）]$", buf[0]) else " "
            blocks.append(("p", {"text": sep.join(buf) if len(buf) > 1 else buf[0]}))
        i += 1
    return blocks


def attrs(s):
    out = {}
    for tok in (s or "").split():
        if tok.startswith("#"):
            out["id"] = tok[1:]
        elif "=" in tok:
            k, v = tok.split("=", 1)
            out[k] = v
    return out


def number(blocks, scheme="chapter", appendix_sep=None):
    """Chapter numbers, figure/table/equation numbers, and the label → number map.

    appendix_sep: separator inside appendix numbers ("" gives 图A1 as some school rules ask); None keeps the
    body separator (A.1 or A-1)."""
    ch, letters, sec = None, iter("ABCDEFGH"), [0, 0]
    count, labels = {"fig": 0, "tab": 0, "eq": 0}, {}
    for kind, b in blocks:
        if kind == "h" and b["level"] == 1:
            if "-" in b["attr"] or "toc" in b["attr"]:
                b["num"] = None
            else:
                ch = next(letters) if "appendix" in b["attr"] else (ch + 1 if isinstance(ch, int) else 1)
                b["num"], sec[:] = ch, [0, 0]
                if scheme != "global" or isinstance(ch, str):  # appendices restart: 图A1 / 图A.1
                    count = dict.fromkeys(count, 0)
        elif kind == "h" and "-" not in b["attr"] and ch is not None:
            sec[b["level"] - 2] += 1
            if b["level"] == 2:
                sec[1] = 0
            b["num"] = f"{ch}." + ".".join(str(x) for x in sec[: b["level"] - 1])
        elif kind in count:
            count[kind] += 1
            if ch is None or scheme == "global" and isinstance(ch, int):
                n = str(count[kind])
            else:
                sep = "-" if scheme == "chapter-dash" else "."
                if isinstance(ch, str) and appendix_sep is not None:
                    sep = appendix_sep
                n = f"{ch}{sep}{count[kind]}"
            b["num"] = n
            if "id" in b:
                labels[b["id"]] = n
    return labels
