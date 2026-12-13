#!/usr/bin/env python3
"""export_notes.py — export speaker notes to 讲稿.md, count spoken characters, estimate the duration.

The notes are the full rehearsal script. After rehearsing, speak from the cue sheet (--cues), not the script.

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
import re
import sys
from pathlib import Path

from pptx import Presentation

STAMP_RE = re.compile(r"^\[≤ \d+:\d{2}\]\s*")
SENTENCE_RE = re.compile(r".+?(?:[。！？!?]|[.](?=\s)|$)", re.S)
CJK_RE = re.compile(r"[一-鿿]")
CJK_GAP_RE = re.compile(r"(?<=[\u3000-\u303f\u4e00-\u9fff\uff00-\uffef])\s+(?=[\u3000-\u303f\u4e00-\u9fff\uff00-\uffef])")
EMU_IN = 914400
BACKUP_RE = re.compile(r"^\s*(备用|Backup)", re.I)


def spoken_units(text, wpm):
    if wpm:
        return len(re.findall(r"[A-Za-z0-9]+(?:['’-][A-Za-z0-9]+)*", text))
    return len(re.findall(r"[一-鿿0-9A-Za-z]", text))


def headline(slide):
    """The page's headline: the longest text set in 20 pt or more near the top (the title on special pages)."""
    found = []
    for sh in slide.shapes:
        if not sh.has_text_frame or not sh.text_frame.text.strip():
            continue
        sizes = [r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size]
        if sizes and max(sizes) >= 20:
            found.append(((sh.top or 0) / EMU_IN >= 1.7, -len(sh.text_frame.text), sh.text_frame.text))
    if not found:
        return ""
    return CJK_GAP_RE.sub("", " ".join(min(found)[2].split()))  # a line break between Chinese characters is no space


def opening(body):
    """The line that starts the page: the first sentence, with the next ones added while it is only a greeting."""
    line = ""
    for m in SENTENCE_RE.finditer(body.strip()):
        line += m.group(0).strip() + ("" if CJK_RE.search(m.group(0)) else " ")
        if len(re.findall(r"[一-鿿]|[A-Za-z0-9]+", line)) >= 12:
            break
    return line.strip()


def mmss(seconds):
    return f"{int(seconds // 60)}:{int(seconds % 60):02d}"


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx")
    ap.add_argument("--out", help="output markdown (default: 讲稿.md next to the deck)")
    ap.add_argument("--cpm", type=float, default=150, help="characters per minute (default 150)")
    ap.add_argument("--wpm", type=float, help="words per minute for English notes (default 130, detected automatically)")
    ap.add_argument("--cues", action="store_true", help="also write 提示词.md, the cue sheet to speak from")
    ap.add_argument("--stamp", action="store_true",
                    help='save a rehearsal copy (<name>_timed.pptx) with "[≤ m:ss]" at the start of each spoken note')
    a = ap.parse_args()

    deck = Path(a.pptx)
    prs = Presentation(deck)
    all_notes = " ".join(s.notes_slide.notes_text_frame.text for s in prs.slides if s.has_notes_slide)
    if not a.wpm and len(re.findall(r"[一-鿿]", all_notes)) < 0.5 * len(re.findall(r"[A-Za-z]+", all_notes)):
        a.wpm = 130
    rate = a.wpm or a.cpm
    rows, elapsed, total_units = [], 0.0, 0
    for k, s in enumerate(prs.slides, 1):
        text = s.notes_slide.notes_text_frame.text if s.has_notes_slide else ""
        body = STAMP_RE.sub("", text)
        backup = s._element.get("show") == "0" or bool(BACKUP_RE.match(body))
        units = spoken_units(body, a.wpm)
        start = elapsed
        if not backup:
            elapsed += units / rate * 60
            total_units += units
            if a.stamp and body.strip():
                s.notes_slide.notes_text_frame.text = f"[≤ {mmss(start)}] {body}"
        rows.append((k, units, None if backup else start, body, headline(s)))

    out = Path(a.out) if a.out else deck.with_name("讲稿.md")
    unit = "词" if a.wpm else "字"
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
                    fo.write(f"| {k} | {mmss(start)} | {head} | {opening(body)} |\n")
        print(f"已写出 {cue_out}")
    if a.stamp:
        timed = deck.with_name(f"{deck.stem}_timed{deck.suffix}")
        prs.save(timed)
        print(f"已写出排练稿 {timed}（保留原文件 {deck.name} 不变）")

    print(f"{'页':>3} {unit:>5} {'到点':>6}")
    for k, units, start, _, _ in rows:
        print(f"{k:>3} {units:>6} {'备用' if start is None else mmss(start):>7}")
    print(f"正文 {total_units} {unit}；每分钟 {rate:g} {unit} → 约 {mmss(elapsed)}")
    short = [k for k, units, start, _, _ in rows if start is not None and units < 10]
    if short:
        print(f"讲稿很短或缺失的页：{short}")
    print(f"已写出 {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
