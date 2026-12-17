#!/usr/bin/env python3
"""export_notes.py — export speaker notes to 讲稿.md, count spoken characters, estimate the duration.

The notes are the full rehearsal script. After rehearsing, speak from the cue sheet (--cues), not the script.

    python export_notes.py talk.pptx --check          # print timing table only; do not write any files
    python export_notes.py talk.pptx --check --minutes 10  # compare spoken notes with a time limit
    python export_notes.py talk.pptx --check --minutes 10 --json  # machine-readable timing JSON
    python export_notes.py talk.pptx                  # writes 讲稿.md next to the deck and prints the timing table
    python export_notes.py talk.pptx --cpm 180        # the speaker's measured pace (characters per minute)
    python export_notes.py talk.pptx --stamp          # write a rehearsal copy talk_timed.pptx with "[≤ m:ss]" in each note
    python export_notes.py talk.pptx --wpm 150        # English notes at another pace (default 130 words per minute)
    python export_notes.py talk.pptx --cues           # also write 提示词.md: per page the time, headline and opening line

English notes are detected automatically and counted in words at 130 per minute.

Counted: CJK characters, digits and Latin letters (punctuation and spaces are not spoken).
Hidden slides and notes starting with "备用" / "Backup" count as backup pages and are left out of the duration.
"""
import argparse
import json
import math
import re
import sys
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

STAMP_RE = re.compile(r"^\[≤ \d+:\d{2}\]\s*")
# Do not split on common English abbreviations (et al., Fig., Dr., Prof., Eq., vs., e.g., i.e.)
SENTENCE_RE = re.compile(
    r".+?(?:[。！？!?]|(?<!\bal)(?<!\bFig)(?<!\bEq)(?<!\bDr)(?<!\bProf)(?<!\bvs)(?<!\be\.g)(?<!\bi\.e)[.](?=\s)|$)",
    re.S,
)
CJK_RE = re.compile(r"[一-鿿]")
CJK_GAP_RE = re.compile(r"(?<=[\u3000-\u303f\u4e00-\u9fff\uff00-\uffef])\s+(?=[\u3000-\u303f\u4e00-\u9fff\uff00-\uffef])")
EMU_IN = 914400
BACKUP_RE = re.compile(r"^\s*(备用|Backup)", re.I)


def spoken_units(text, wpm):
    if wpm:
        return len(re.findall(r"[A-Za-z0-9]+(?:['’-][A-Za-z0-9]+)*", text))
    return len(re.findall(r"[一-鿿0-9A-Za-z]", text))


def _banner_bottom(slide, sw_in):
    """Height (in) of a full-width top accent banner on content slides, else 0."""
    best = 0.0
    for sh in slide.shapes:
        try:
            is_auto = sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
        except Exception:
            is_auto = False
        if is_auto and sh.top == 0 and (sh.width or 0) >= 0.98 * sw_in * EMU_IN:
            h_in = (sh.height or 0) / EMU_IN
            if 0.4 <= h_in <= 0.8:
                best = max(best, h_in)
    return best


def _md_cell(text):
    return " ".join(text.split()).replace("|", "\\|")


def headline(slide, sw_in=13.333):
    """The page's headline: the longest text set in 20 pt or more below any top banner (the title on special pages)."""
    banner_end = _banner_bottom(slide, sw_in)
    found = []
    for sh in slide.shapes:
        if not sh.has_text_frame or not sh.text_frame.text.strip():
            continue
        top_in = (sh.top or 0) / EMU_IN
        if banner_end and top_in < banner_end - 0.05:
            continue  # skip the section kicker on the top banner
        sizes = [r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size]
        if sizes and max(sizes) >= 20:
            found.append((top_in >= 1.7, -len(sh.text_frame.text), sh.text_frame.text))
    if not found:
        return ""
    return CJK_GAP_RE.sub("", " ".join(min(found)[2].split()))  # a line break between Chinese characters is no space


def opening(body):
    """The line that starts the page: the first sentence, with the next ones added while it is only a greeting."""
    line = ""
    for m in SENTENCE_RE.finditer(body.strip()):
        line += m.group(0).strip() + ("" if CJK_RE.search(m.group(0)) else " ")
        min_toks = 12 if CJK_RE.search(line) else 6
        if len(re.findall(r"[一-鿿]|[A-Za-z0-9]+", line)) >= min_toks:
            break
    return line.strip()


def mmss(seconds):
    seconds = round(seconds)
    return f"{int(seconds // 60)}:{int(seconds % 60):02d}"


def positive(value):
    number = float(value)
    if not math.isfinite(number) or number <= 0:
        raise argparse.ArgumentTypeError("expected a finite positive number")
    return number


def read_notes(slide):
    frame = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    body = STAMP_RE.sub("", frame.text if frame is not None else "")
    hidden = slide._element.get("show") in ("0", "false")
    return body, hidden or bool(BACKUP_RE.match(body))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx")
    ap.add_argument("--out", help="output markdown (default: 讲稿.md next to the deck)")
    pace = ap.add_mutually_exclusive_group()
    pace.add_argument("--cpm", type=positive, help="force character counting at this pace (default 150)")
    pace.add_argument("--wpm", type=positive, help="force word counting at this pace (English default 130)")
    ap.add_argument("--minutes", type=positive, help="spoken time budget in minutes, excluding Q&A")
    ap.add_argument("--cues", action="store_true", help="also write 提示词.md, the cue sheet to speak from")
    ap.add_argument("--check", action="store_true",
                    help="only print word counts and estimated duration; do not write markdown files")
    ap.add_argument("--stamp", action="store_true",
                    help='save a rehearsal copy (<name>_timed.pptx) with "[≤ m:ss]" at the start of each spoken note')
    ap.add_argument("--json", action="store_true", help="output timing summary as JSON")
    a = ap.parse_args()
    if a.check and a.stamp:
        ap.error("--check is read-only and cannot be used with --stamp")

    deck = Path(a.pptx)
    prs = Presentation(deck)
    notes = [read_notes(s) for s in prs.slides]
    spoken = " ".join(body for body, backup in notes if not backup)
    if not (a.cpm or a.wpm) and len(CJK_RE.findall(spoken)) < 0.5 * len(re.findall(r"[A-Za-z]+", spoken)):
        a.wpm = 130
    rate = a.wpm or a.cpm or 150
    sw_in = (prs.slide_width or int(13.333 * EMU_IN)) / EMU_IN
    rows, elapsed, total_units = [], 0.0, 0
    for k, s in enumerate(prs.slides, 1):
        body, backup = notes[k - 1]
        units = spoken_units(body, a.wpm)
        start = elapsed
        if not backup:
            total_units += units
            elapsed = total_units / rate * 60
            if a.stamp and body.strip():
                s.notes_slide.notes_text_frame.text = f"[≤ {mmss(start)}] {body}"
        rows.append((k, units, None if backup else start, body, headline(s, sw_in)))

    unit = "词" if a.wpm else "字"
    out = None
    if not a.check:
        out = Path(a.out) if a.out else deck.with_name("讲稿.md")
        with open(out, "w", encoding="utf-8") as fo:
            fo.write(f"# 讲稿（{deck.name} 备注）\n\n")
            fo.write(f"正文 {total_units} {unit}，按每分钟 {rate:g} {unit}约 {mmss(elapsed)}。\n\n")
            for k, units, start, body, _ in rows:
                tag = "备用" if start is None else f"≤ {mmss(start)}"
                fo.write(f"## 第 {k} 页（{units} {unit}，{tag}）\n\n{body.strip()}\n\n")
        if a.cues:
            cue_out = out.with_name("提示词.md")
            with open(cue_out, "w", encoding="utf-8") as fo:
                fo.write(f"# 提示词（{deck.name}）\n\n上台看这一页，不念讲稿。每页：到点时间、标题、开口第一句。\n\n")
                fo.write("| 页 | 到点 | 标题 | 开口 |\n|---|---|---|---|\n")
                for k, units, start, body, head in rows:
                    if start is not None:
                        fo.write(f"| {k} | {mmss(start)} | {_md_cell(head)} | {_md_cell(opening(body))} |\n")
            print(f"已写出 {cue_out}")
    if a.stamp:
        timed = deck.with_name(f"{deck.stem}_timed{deck.suffix}")
        prs.save(timed)
        print(f"已写出排练稿 {timed}（保留原文件 {deck.name} 不变）")

    short = [k for k, units, start, _, _ in rows if start is not None and units < 10]
    missing = [k for k, units, start, _, _ in rows if start is not None and not units]
    over_units = (total_units - math.floor(a.minutes * rate)) if a.minutes else None
    over_sec = round(elapsed - a.minutes * 60) if a.minutes else None
    if a.json:
        payload = {
            "file": deck.name,
            "rate": rate,
            "unit": "words" if a.wpm else "chars",
            "minutes_budget": a.minutes,
            "main_units": total_units,
            "estimated_seconds": round(elapsed),
            "estimated_mmss": mmss(elapsed),
            "over_budget_units": max(0, over_units) if over_units is not None else 0,
            "over_budget_seconds": max(0, over_sec) if over_sec is not None else 0,
            "short_slides": short,
            "missing_main_notes": missing,
            "slides": [
                {
                    "page": k,
                    "units": units,
                    "start_mmss": None if start is None else mmss(start),
                    "backup": start is None,
                    "headline": head,
                }
                for k, units, start, _, head in rows
            ],
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return 0
    print(f"{'页':>3} {unit:>5} {'到点':>6}")
    for k, units, start, _, _ in rows:
        print(f"{k:>3} {units:>6} {'备用' if start is None else mmss(start):>7}")
    print(f"正文 {total_units} {unit}；每分钟 {rate:g} {unit} → 约 {mmss(elapsed)}")
    if short:
        print(f"讲稿很短或缺失的页：{short}")
    if a.minutes:
        excess = over_units
        if excess > 0:
            print(f"超时 {mmss(math.ceil(elapsed - a.minutes * 60))}，至少需精简 {excess} {unit}。")
        elif not total_units or missing:
            print("主讲页讲稿缺失，无法判断是否满足限时。")
        else:
            print(f"预计余量 {mmss(max(0, a.minutes * 60 - elapsed))}（未计停顿和现场演示）。")
    if out is not None:
        print(f"已写出 {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
