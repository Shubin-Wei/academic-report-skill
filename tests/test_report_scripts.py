"""Tests for the academic-report scripts: python -m pytest tests"""
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

import pymupdf
import pytest

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = ROOT / "skills" / "academic-report" / "scripts"
sys.path.insert(0, str(SCRIPTS))

from report_md import number, parse  # noqa: E402


def run(script, *args, cwd=None):
    return subprocess.run([sys.executable, str(SCRIPTS / script), *map(str, args)], cwd=cwd,
                          capture_output=True, text=True)


def has_pandoc():
    if shutil.which("pandoc"):
        return True
    try:
        import pypandoc
        return bool(pypandoc.get_pandoc_path())
    except Exception:
        return False


# ---------------------------------------------------------------- report.md
def test_parse_and_number():
    md = """# 摘要 {-}
text

# 绪论
## 背景
![a](a.png){#fig:a width=0.5}

Table: t {#tab:t}
| x | y |
|---|:---:|
| 1 | 2 |

$$ a = b $$ {#eq:e}

# 方法
![b](b.png){#fig:b}

# 代码 {appendix}
![c](c.png){#fig:c}
"""
    blocks = parse(md)
    labels = number(blocks)
    assert labels == {"fig:a": "1.1", "tab:t": "1.1", "eq:e": "1.1", "fig:b": "2.1", "fig:c": "A.1"}
    tab = next(b for k, b in blocks if k == "tab")
    assert tab["parts"] == [{"head": ["x", "y"], "rows": [["1", "2"]], "align": ["l", "c"]}]
    assert number(parse(md), "global")["fig:b"] == "2"
    assert number(parse(md), "chapter-dash")["fig:b"] == "2-1"


def test_appendix_numbering():
    md = "# A\n![a](a.png){#fig:a}\n\n# B {appendix}\n![b](b.png){#fig:b}\n"
    assert number(parse(md))["fig:b"] == "A.1"
    assert number(parse(md), "chapter", "")["fig:b"] == "A1"
    assert number(parse(md), "global") == {"fig:a": "1", "fig:b": "A.1"}  # appendices restart with a letter


def test_table_blocks_and_footnotes():
    md = ("正文[^n1]。\n\nTable: t {#tab:t}\n| a | b |\n|---|---|\n| 1 | 2 |\n\n| a | c |\n|---|---:|\n| 1 | 3 |\n\n"
          "后文。\n[^n1]: 注释内容。\n")
    blocks = parse(md)
    tab = next(b for k, b in blocks if k == "tab")
    assert [p["head"] for p in tab["parts"]] == [["a", "b"], ["a", "c"]] and tab["parts"][1]["align"] == ["l", "r"]
    assert ("fn", {"id": "n1", "text": "注释内容。"}) in blocks
    assert ("p", {"text": "后文。"}) in blocks           # the footnote text is not part of the paragraph above


def test_comment_block_is_skipped():
    blocks = parse("<!--\n![x](missing.png)\n-->\n\ntext")
    assert blocks == [("p", {"text": "text"})]


# ---------------------------------------------------------------- build_docx
@pytest.mark.skipif(not has_pandoc(), reason="pandoc needed for equations")
def test_build_example(tmp_path):
    pytest.importorskip("docx")
    src = ROOT / "examples" / "academic-report"
    shutil.copytree(src / "docx", tmp_path / "docx", ignore=shutil.ignore_patterns("*.docx", "*.pdf", "*_preview"))
    shutil.copytree(src / "figures", tmp_path / "figures")
    r = run("build_docx.py", tmp_path / "docx" / "report.toml")
    assert r.returncode == 0, r.stderr
    docx = tmp_path / "docx" / "report.docx"
    xml = zipfile.ZipFile(docx).read("word/document.xml").decode()
    assert "图3.1" in xml and "表3.1" in xml and "式(2.1)" in xml
    assert "<m:oMath" in xml                                   # native Word equation
    assert 'w:fmt="lowerRoman"' in xml and 'w:fmt="decimal"' in xml
    fonts = zipfile.ZipFile(docx).read("word/fontTable.xml").decode()
    assert "Courier" not in fonts and "MS Mincho" not in fonts
    audit = run("audit_report.py", docx)
    assert audit.returncode == 0, audit.stdout
    assert 'w:hAnsi="宋体"' in xml                              # “ ” set in the Chinese font, not as English quotes


def test_build_keywords_footnotes_chinese_headings(tmp_path):
    pytest.importorskip("docx")
    (tmp_path / "report.toml").write_text('title = "题目"\n[page]\nheading_numbers = "chinese"\n'
                                          'footnote_numbers = "circle"\n', encoding="utf-8")
    (tmp_path / "report.md").write_text("# 摘要 {-}\n摘要。\n\n**关键词：**甲，乙\n\n# 绪论\n## 背景\n### 细节\n"
                                        "正文[^a]。\n\n[^a]: 注释。\n", encoding="utf-8")
    r = run("build_docx.py", tmp_path / "report.toml")
    assert r.returncode == 0, r.stderr
    z = zipfile.ZipFile(tmp_path / "report.docx")
    xml = z.read("word/document.xml").decode()
    assert "一、绪论" in xml and "（一）背景" in xml and "1. 细节" in xml
    kw = xml[xml.rindex("<w:p>", 0, xml.index("关键词")):xml.index("关键词")]
    assert 'w:firstLine="0"' in kw                       # 关键词 starts at the margin
    assert 'w:footnoteReference w:id="1"' in xml and "decimalEnclosedCircleChinese" in xml
    assert "注释。" in z.read("word/footnotes.xml").decode()


def test_build_continued_tables(tmp_path):
    pytest.importorskip("docx")
    from lo_export import lo_python
    if not lo_python():
        pytest.skip("LibreOffice needed to find page breaks")
    rows = "\n".join(f"| 站点{i} | {i} |" for i in range(1, 90))
    (tmp_path / "report.toml").write_text('title = "题目"\n', encoding="utf-8")
    (tmp_path / "report.md").write_text(f"# 结果\n见 @tab:a 和 @tab:b。\n\nTable: 长表 {{#tab:a}}\n| 站点 | 值 |\n|---|---|\n"
                                        f"{rows}\n\nTable: 分块 {{#tab:b}}\n| 站点 | A |\n|---|---|\n| 甲 | 1 |\n\n"
                                        "| 站点 | B |\n|---|---|\n| 甲 | 2 |\n", encoding="utf-8")
    r = run("build_docx.py", tmp_path / "report.toml")
    assert r.returncode == 0, r.stderr
    xml = zipfile.ZipFile(tmp_path / "report.docx").read("word/document.xml").decode()
    assert xml.count("续表1.1") >= 1 and xml.count("表1.1　长表") == 1   # caption once, 续表 on later pages
    assert "续表1.2（接上页）" in xml and "（接下页）" in xml
    pdf = run("check_pdf.py", tmp_path / "report.docx", "--out", tmp_path / "work")
    assert "runs over" not in pdf.stdout, pdf.stdout


def test_build_thesis_front_matter(tmp_path):
    pytest.importorskip("docx")
    (tmp_path / "report.toml").write_text("""title = "题目"
[page]
front_numbering = "upperRoman"
appendix_sep = ""
[headings]
h3 = { font = "宋体", bold = true, indent = 2, space = 0.5 }
[title_page]
fields = [["姓名", ""]]
[declaration]
title = "原创性声明"
text = "声明原文。"
""", encoding="utf-8")
    (tmp_path / "report.md").write_text("""# 摘要 {-}
摘要。

# ABSTRACT {-}
Abstract.

# 绪论
## 背景
### 现状
正文。

# 参考文献 {-}
[1] A. One[J]. J, 2020.

# 代码 {appendix}
![附图](f.png){#fig:x width=0.3}
""", encoding="utf-8")
    shutil.copy(ROOT / "examples" / "academic-report" / "figures" / "decay.png", tmp_path / "f.png")
    r = run("build_docx.py", tmp_path / "report.toml")
    assert r.returncode == 0, r.stderr
    z = zipfile.ZipFile(tmp_path / "report.docx")
    xml, styles = z.read("word/document.xml").decode(), z.read("word/styles.xml").decode()
    assert 'w:fmt="upperRoman"' in xml and "原创性声明" in xml and "图A1" in xml
    assert xml.index("原创性声明") < xml.index("摘要")
    assert 'w:beforeLines="50"' in styles


@pytest.mark.skipif(not has_pandoc(), reason="pandoc needed for equations")
def test_build_english_manuscript(tmp_path):
    pytest.importorskip("docx")
    src = ROOT / "examples" / "academic-report"
    shutil.copytree(src / "docx-en", tmp_path / "docx-en", ignore=shutil.ignore_patterns("*.docx", "*.pdf"))
    shutil.copytree(src / "figures", tmp_path / "figures")
    r = run("build_docx.py", tmp_path / "docx-en" / "manuscript.toml")
    assert r.returncode == 0, r.stderr
    xml = zipfile.ZipFile(tmp_path / "docx-en" / "manuscript.docx").read("word/document.xml").decode()
    assert xml.count('w:vertAlign w:val="superscript"') == 3      # author and affiliation marks survive
    assert "TOC \\o" not in xml                                   # journals have no table of contents
    assert "(simulated data). Note: circles" in xml                # the figure note moves with its caption


# ---------------------------------------------------------------- audit_report
def audit(tmp_path, text, name="r.md"):
    f = tmp_path / name
    f.write_text(text, encoding="utf-8")
    r = run("audit_report.py", f)
    return r.returncode, r.stdout


def test_audit_clean_example():
    for md in ("docx", "docx-en"):
        r = run("audit_report.py", ROOT / "examples" / "academic-report" / md / "report.md")
        assert r.returncode == 0 and "0 FAIL, 0 WARN" in r.stdout, r.stdout


def test_audit_author_year(tmp_path):
    code, out = audit(tmp_path, """# 引言
城市热岛已有研究（Oke, 1982; Smith et al., 2020），如@fig:a所示。作者说"这样"。

![图](x.png){#fig:a}

![图](y.png){#fig:b}

# 参考文献 {-}
Oke T R, 1982. The energetic basis of the urban heat island[J]. QJRMS, 108(455): 1-24.

Lee K, 2019. Unused[J]. Journal, 1: 1-2.
""")
    assert code == 1
    assert "(Smith et al., 2020) has no reference-list entry" in out.replace("citation ", "")
    assert "reference never cited: Lee 2019" in out
    assert "figure 1.2 is never mentioned" in out
    assert "straight quote" in out


def test_audit_giveaways(tmp_path):
    code, out = audit(tmp_path, """# 引言
以下是修改后的报告。根据您提供的资料，××大学的样地见[此处插入图1]。

As an AI language model, I cannot access the paper; let me know. ✅
""")
    assert code == 1
    for hit in ("以下是修改后的", "根据您", "××大学", "[此处插入图1]", "As an AI", "I cannot access", "let me know", "✅"):
        assert f"「{hit}」" in out, (hit, out)
    tex = tmp_path / "m.tex"
    tex.write_text("\\documentclass{article}\n\\begin{document}\n\\section{引言}\n"
                   "城市公园的**降温距离**随面积增大，这一规律在多个城市均有观测。\n\\end{document}\n", encoding="utf-8")
    assert "Markdown left in the text" in run("audit_report.py", tex).stdout


def test_audit_secondary_citation_counts_source_only(tmp_path):
    code, out = audit(tmp_path, """# 引言
该公式见（Yielding et al., 1997，转引自 Pei et al., 2015）。

# 参考文献 {-}
Pei Y, Paton D A, Knipe R J, et al., 2015. A review of fault sealing behaviour[J]. Journal, 1: 1-2.
""")
    assert "C1" not in out, out


def test_audit_numeric_order(tmp_path):
    code, out = audit(tmp_path, """# 引言
先引[2]，再引[1]。

# 参考文献 {-}
[1] A. One[J]. J, 2020.

[2] B. Two[J]. J, 2021.
""")
    assert code == 1 and "not numbered in order" in out


def test_audit_language_warnings(tmp_path):
    _, out = audit(tmp_path, """# 为什么会这样？
结果都很好，仅供参考。我们进行分析，长度为5km。值得注意的是，差异显著。

# 参考文献 {-}
""")
    for code in ("H1", "口语词", "防御式", "空洞安全词", "过度顺滑", "Z3", "S1"):
        assert code in out, code


def test_audit_numbers_and_heading_punctuation(tmp_path):
    _, out = audit(tmp_path, """# 摘要 {-}
大型公园降温2.42 °C、166 m，小型公园1.30 °C、54 m，区间150–180 m和40–75 m。

**关键词：**甲；乙；丙

# 结果、讨论
如@fig:a所示（Oke, 1982），2026年的第3章和式(2.1)给出的规律在（1）中说明。

![图](x.png){#fig:a}

# 参考文献 {-}
Oke T R, 1982. The energetic basis of the urban heat island[J]. QJRMS, 108(455): 1-24.
""")
    assert out.count("N1") == 1 and "6 numeric values" in out    # citations, years, cross-references not counted
    assert "punctuation in heading" in out
    assert "abstract" in out and "3 keywords" in out


def test_audit_english(tmp_path):
    _, out = audit(tmp_path, "# Introduction\nWe delve into this crucial topic. It's novel.\n", "e.md")
    assert "contraction" in out and "delve" in out


def test_audit_four_ai_traits(tmp_path):
    _, out = audit(tmp_path, """# 引言
城市公园的降温不仅改变了园内气温，而且影响周边街区，具有重要意义。本节将从三个方面介绍。综上所述，结果良好。

# 参考文献 {-}
""")
    for name in ("空洞安全词", "对称递进", "助手腔"):
        assert name in out, name
    para = "此外，公园降温随面积增大，边界外的降温范围也更大，这一规律在多个城市的观测中都能看到。"
    _, out = audit(tmp_path, "# 引言\n" + "\n\n".join([para] * 5) + "\n\n# 参考文献 {-}\n", "s.md")
    assert "5 of 5 paragraphs open with a linking word" in out
    _, out = audit(tmp_path, "# Introduction\nThis study not only maps the effect but also explains it. "
                   "In summary, we hope this helps.\n", "e.md")
    assert "symmetric build-up" in out and "assistant voice" in out


def test_audit_chinese_quotes(tmp_path):
    code, out = audit(tmp_path, """# 引言
所谓”冷岛”是指公园内部，其‘边界’另有定义，「范围」不同，“降温距离未闭合。

# 参考文献 {-}
""")
    assert code == 1 and "unpaired or reversed quote" in out and "never closed" in out
    assert "single quotes outside" in out and "corner bracket" in out


def test_audit_labels(tmp_path):
    code, out = audit(tmp_path, """# 摘要 {-}
全球导航卫星系统（Global Navigation Satellite System, GNSS）观测显示公园的“降温尾巴”。

# 引言
全球导航卫星系统（Global Navigation Satellite System, GNSS）已用于城市气候（Oke, 1982），各研究对“降温距离”的定义不一。

全球导航卫星系统（GNSS）测得的“降温尾巴”说明温度—距离关系和观测-推断链条。

“降温尾巴”在北京——上海一带都有，距离（m）见图 1（a）。

# 参考文献 {-}
Oke T R, 1982. The energetic basis of the urban heat island[J]. QJRMS, 108(455): 1-24.
""")
    assert code == 1
    assert "gloss「gnss」given 2 times in the body" in out           # the abstract counts apart
    assert "satellite system" not in out and "in the abstract" not in out
    assert "「降温尾巴」with no source" in out and "「降温尾巴」quoted again" in out
    assert "「降温距离」" not in out                                  # cited in its paragraph
    assert "「度—距」" in out and "「测-推」" in out
    assert "dash「京" not in out and "「m」" not in out and "「a」" not in out
    code, out = audit(tmp_path, """# Introduction
Ambient noise tomography (ANT) maps the crust. Our ANT model uses a noise-source-dependent correction for the
signal-to-noise ratio and out-of-plane waves, which we call the "fast lid".

Repeated ambient noise tomography (ANT) differs (Oke, 1982), as the "cooling distance" does.
""", "e.md")
    assert "gloss「ant」given 2 times" in out and "「noise-source-dependent」" in out
    assert "signal-to-noise" not in out and "out-of-plane" not in out
    assert "「fast lid」with no source" in out and "cooling distance" not in out


def test_audit_numeric_citations_superscript(tmp_path):
    docx = pytest.importorskip("docx")
    Document = docx.Document
    doc = Document()
    doc.add_heading("引言", 1)
    p = doc.add_paragraph("城市热岛已有大量研究")
    p.add_run("[1]").font.superscript = True
    p.add_run("，文献[2]给出了公园的降温距离。")
    doc.add_heading("参考文献", 1)
    doc.add_paragraph("[1] Oke T R. The energetic basis of the urban heat island[J]. QJRMS, 1982, 108(455): 1-24.")
    doc.add_paragraph("[2] Bowler D E. Urban greening to cool towns and cities[J]. LUP, 2010, 97(3): 147-155.")
    doc.save(tmp_path / "n.docx")
    r = run("audit_report.py", tmp_path / "n.docx")
    assert "numeric citation not superscript: [2]" in r.stdout
    assert "not superscript: [1]" not in r.stdout
    assert "citation number used as a word" in r.stdout
    r = run("audit_report.py", tmp_path / "n.docx", "--inline-numeric")
    assert "C3" not in r.stdout


def test_audit_flags_drawn_diagrams(tmp_path):
    code, out = audit(tmp_path, "# 方法\n流程如下。\n\n```mermaid\ngraph LR; A-->B\n```\n\n# 参考文献 {-}\n")
    assert code == 1 and "F4" in out
    tex = tmp_path / "m.tex"
    tex.write_text("\\begin{document}\n\\section{方法}\n流程见下图。\n\\begin{tikzpicture}\\node{A};"
                   "\\end{tikzpicture}\n\\begin{tikzpicture}\\begin{axis}\\addplot{x};\\end{axis}"
                   "\\end{tikzpicture}\n\\end{document}\n", encoding="utf-8")
    r = run("audit_report.py", tex)
    assert r.stdout.count("F4") == 1     # the pgfplots axis plots data


# ---------------------------------------------------------------- check_pdf
def make_pdf(path, pages):
    """pages: list of lists of ("text", y, x, string[, size]) / ("img", y0, y1) / ("rule", y)."""
    doc = pymupdf.open()
    for items in pages:
        p = doc.new_page(width=595, height=842)
        p.insert_text((280, 40), "Header", fontsize=9)
        for it in items:
            if it[0] == "text":
                p.insert_text((it[2], it[1]), it[3], fontsize=it[4] if len(it) > 4 else 12)
            elif it[0] == "rule":
                p.draw_line((100, it[1]), (500, it[1]), width=1)
            else:
                pix = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 40, 40), False)
                pix.clear_with(200)
                p.insert_image(pymupdf.Rect(150, it[1], 450, it[2]), pixmap=pix)
    doc.save(path)


def test_check_pdf_flags_float_inside_paragraph_and_lonely_figure(tmp_path):
    body = [("text", 100 + 20 * k, 72, "This is an ordinary line of body text that keeps going") for k in range(35)]
    body[-1] = ("text", 780, 72, "and this sentence continues onto the next page without")
    cont = [("img", 80, 380), ("text", 400, 72, "ending here. A new sentence starts on this page."),
            ("text", 420, 96, "Indented new paragraph text continues for a while here.")]
    cont += [("text", 440 + 20 * k, 72, "More ordinary body text fills the remaining page space.") for k in range(17)]
    lonely = [("img", 80, 700)]
    end = [("text", 100 + 20 * k, 72, "Closing body text on the final page of this document.") for k in range(35)]
    pdf = tmp_path / "t.pdf"
    make_pdf(pdf, [body, cont, lonely, end])
    r = run("check_pdf.py", pdf)
    assert r.returncode == 1
    assert "p  2" in r.stdout and "interrupts a paragraph" in r.stdout
    assert "alone on a page" in r.stdout


def test_check_pdf_writes_only_to_work_folder(tmp_path):
    deliver, work = tmp_path / "deliver", tmp_path / "work"
    deliver.mkdir()
    page = [("text", 100 + 20 * k, 72, "Body text line for the preview test page.") for k in range(30)]
    make_pdf(deliver / "r.pdf", [page, page])
    run("check_pdf.py", deliver / "r.pdf", "--sheet", "--pages", "1", "--out", work)
    assert [f.name for f in deliver.iterdir()] == ["r.pdf"]
    assert (work / "sheet1.png").exists() and (work / "page001.png").exists()


def test_check_pdf_flags_caption_split_from_figure(tmp_path):
    full = [("text", 100 + 20 * k, 72, "Ordinary body text line that fills this page to the bottom.") for k in range(30)]
    first = full + [("img", 700, 790)]
    second = [("text", 100, 250, "Fig. 1.1 Caption on the wrong page")]
    second += [("text", 130 + 20 * k, 72, "Body text continues after the separated caption here.") for k in range(30)]
    pdf = tmp_path / "c.pdf"
    make_pdf(pdf, [first, second, full])
    r = run("check_pdf.py", pdf)
    assert "different page from its figure" in r.stdout, r.stdout


def lines(y0, n, text="Ordinary body text line that fills this page down to the bottom."):
    return [("text", y0 + 20 * k, 72, text) for k in range(n)]


def test_check_pdf_flags_blank_left_by_a_figure_that_did_not_fit(tmp_path):
    first = lines(100, 20) + [("text", 500, 72, "The decay is shown in Fig. 1 and it is clear.")]
    second = [("img", 80, 380), ("text", 400, 250, "Fig. 1 Decay of cooling with distance")] + lines(430, 18)
    end = lines(100, 35)
    pdf = tmp_path / "g.pdf"
    make_pdf(pdf, [first, second, end])
    r = run("check_pdf.py", pdf)
    assert r.returncode == 1
    assert "blank at the bottom" in r.stdout and "Fig. 1 at the top of p2 did not fit" in r.stdout, r.stdout
    assert "before its first mention" not in r.stdout


def test_check_pdf_allows_blank_before_a_chapter_or_section(tmp_path):
    first = lines(100, 20)
    second = [("text", 100, 72, "2 Methods", 16)] + lines(140, 32)
    end = lines(100, 35)
    pdf = tmp_path / "h.pdf"
    make_pdf(pdf, [first, second, end])
    r = run("check_pdf.py", pdf)
    assert r.returncode == 0, r.stdout


def test_check_pdf_flags_blank_band_inside_a_page(tmp_path):
    page = lines(100, 10) + lines(400, 20)
    pdf = tmp_path / "b.pdf"
    make_pdf(pdf, [page, lines(100, 35)])
    r = run("check_pdf.py", pdf)
    assert "blank band" in r.stdout and r.returncode == 1, r.stdout


def test_check_pdf_flags_float_before_its_mention(tmp_path):
    page = [("img", 80, 300), ("text", 320, 250, "Fig. 1 Decay of cooling with distance")]
    page += [("text", 350, 250, "Table 1 Fitted parameters"), ("rule", 362), ("text", 380, 120, "Park  Area"),
             ("rule", 392)]
    page += lines(420, 18)[:-1] + [("text", 760, 72, "As Fig. 1 shows, and Table 1 lists, the effect decays.")]
    pdf = tmp_path / "m.pdf"
    make_pdf(pdf, [page, lines(100, 35)])
    r = run("check_pdf.py", pdf)
    assert "figure 1 (p1) comes before its first mention" in r.stdout, r.stdout
    assert "table 1 (p1) comes before its first mention" in r.stdout, r.stdout


def test_audit_figures_tables_and_order(tmp_path):
    plain = "# 引言\n\n" + "\n\n".join(["城市公园的降温效应受面积、形状和植被结构影响。" * 20] * 8)
    code, out = audit(tmp_path, plain, "plain.md")
    assert "F3" not in out                               # figures and tables only where they help: none is required
    early = ("# 结果\n\n![衰减](a.png){#fig:a}\n\nTable: 参数 {#tab:t}\n| x | y |\n|---|---|\n| 1 | 2 |\n\n"
             "降温幅度随距离减小（@fig:a），参数见 @tab:t。\n")
    code, out = audit(tmp_path, early, "early.md")
    assert code == 1 and "figure 1.1 appears before the text first mentions it" in out, out


def test_audit_reference_entries_end_with_full_stop(tmp_path):
    md = ("# 引言\n已有研究^[1,2]^。\n\n# 参考文献 {-}\n[1] OKE T R. The energetic basis of the urban heat island[J]. "
          "Q J R Meteorol Soc, 1982, 108(455): 1-24\n\n[2] BOWLER D E, et al. Urban greening[J]. Landsc Urban Plan, "
          "2010, 97(3): 147-155.\n")
    _, out = audit(tmp_path, md)
    assert out.count("C4") == 1 and "1-24" in out


def test_check_pdf_flags_table_running_over_without_continued_line(tmp_path):
    first = lines(100, 30) + [("text", 720, 250, "Table 1 Parameters"), ("rule", 730), ("text", 745, 120, "Park"),
                              ("rule", 750), ("text", 770, 120, "A 1")]
    bare = [("rule", 90), ("text", 104, 120, "Park"), ("rule", 110), ("text", 130, 120, "B 2"), ("rule", 140)]
    marked = [("text", 80, 400, "Table 1 (continued)")] + bare
    for second, flagged in ((bare, True), (marked, False)):
        pdf = tmp_path / "t.pdf"
        make_pdf(pdf, [first, second + lines(170, 30), lines(100, 35)])
        r = run("check_pdf.py", pdf)
        assert ("runs over from p1" in r.stdout) == flagged, r.stdout


def test_check_pdf_flags_keywords(tmp_path):
    page = [("text", 100, 250, "Abstract", 16)] + lines(140, 33)
    pdf = tmp_path / "k.pdf"
    make_pdf(pdf, [page, [("text", 100, 96, "Keywords: urban heat; park")] + lines(130, 33), lines(100, 35)])
    r = run("check_pdf.py", pdf)
    assert "keywords line indented" in r.stdout and "keywords on another page" in r.stdout, r.stdout


def test_check_pdf_json_and_ooxml_sanitize(tmp_path):
    import json
    import check_pdf
    pdf = tmp_path / "ok.pdf"
    make_pdf(pdf, [lines(100, 34)])
    r = run("check_pdf.py", pdf, "--json")
    assert r.returncode == 0, r.stderr
    data = json.loads(r.stdout)
    assert data["status"] in ("pass", "warn") and data["fail_count"] == 0 and data["pages"] == 1

    dirty = tmp_path / "dirty.docx"
    clean = tmp_path / "clean.docx"
    rels = (
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
        'Target="file:///etc/passwd" TargetMode="External"/>'
        '<Relationship Id="r2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
        'Target="https://example.com" TargetMode="External"/>'
        '</Relationships>'
    )
    with zipfile.ZipFile(dirty, "w") as z:
        z.writestr("word/_rels/document.xml.rels", rels)
        z.writestr("word/document.xml", "<w:document/>")
    out = check_pdf.sanitize_ooxml_links(dirty, clean)
    assert out == clean
    cleaned_rels = zipfile.ZipFile(clean).read("word/_rels/document.xml.rels").decode("utf-8")
    assert "file:///etc/passwd" not in cleaned_rels and "about:blank" in cleaned_rels
    assert "https://example.com" in cleaned_rels


def test_audit_reads_biblatex_bbl(tmp_path):
    (tmp_path / "m.tex").write_text("\\begin{document}\n\\section{引言}\n已有研究\\parencite{oke1982}。\n\\end{document}\n",
                                    encoding="utf-8")
    (tmp_path / "m.bbl").write_text("\\entry{oke1982}{article}{}\n\\endentry\n", encoding="utf-8")
    r = run("audit_report.py", tmp_path / "m.tex")
    assert "C1" not in r.stdout, r.stdout


def test_example_latex_style_matches_template():
    a = ROOT / "skills" / "academic-report" / "assets" / "latex" / "zh" / "reportstyle.sty"
    b = ROOT / "examples" / "academic-report" / "latex" / "reportstyle.sty"
    assert a.read_text(encoding="utf-8") == b.read_text(encoding="utf-8")


def test_latex_include_boundary_subfile_and_gb18030(tmp_path):
    outside = tmp_path / "secret.tex"
    outside.write_text("\\section{泄露}\n绝密内容。\n", encoding="utf-8")
    proj = tmp_path / "proj"
    (proj / "chapters").mkdir(parents=True)
    (proj / "chapters" / "ch1.tex").write_bytes(
        "\\section{背景}\n城市公园在夏季午后具有降温效应。\n".encode("gb18030")
    )
    main = proj / "main.tex"
    main.write_text(
        "\\begin{document}\n\\subfile{chapters/ch1}\n\\input{../secret}\n\\end{document}\n",
        encoding="utf-8",
    )
    r = run("audit_report.py", main)
    assert r.returncode == 1
    assert "I1" in r.stdout and "outside project root" in r.stdout
    assert "GB18030" in r.stdout
    assert "泄露" not in r.stdout


def test_audit_flags_unresolved_crossref(tmp_path):
    code, out = audit(tmp_path, "# 结果\n见@fig:missing。\n\n# 参考文献 {-}\n")
    assert code == 1
    assert "F3" in out and "unresolved cross-reference" in out


def test_audit_protects_direct_quotes_and_checks_english_participial_padding(tmp_path):
    code, out = audit(
        tmp_path,
        "# 引言\n原文写道：“这一工作具有重要意义，为后续研究奠定了坚实基础。”（Oke, 1982）。\n"
        "大型公园边界外300 m内午后气温低于周边街区。\n\n"
        "# 参考文献 {-}\nOke T R, 1982. The energetic basis of the urban heat island[J]. QJRMS, 108(455): 1-24.\n",
    )
    assert code == 0 and "Z4" not in out, out

    code_en, out_en = audit(
        tmp_path,
        "# Results\nParks cool adjacent streets, highlighting the need for urban planning.\n",
        name="en.md",
    )
    assert code_en == 0 and "E2" in out_en, out_en


def test_audit_blind_review_flags_identity_leaks(tmp_path):
    import json
    leaky = tmp_path / "leaky.md"
    leaky.write_text(
        "# 引言\n\n作者：张三。\n我们前期工作已在 https://github.com/example-lab/proj 公开，"
        "受国家自然科学基金项目42070001资助。\n\n# 致谢 {-}\n感谢李四老师指导。\n",
        encoding="utf-8",
    )
    r = run("audit_report.py", leaky, "--blind", "--blind-names", "张三,李四", "--json")
    assert r.returncode == 1
    data = json.loads(r.stdout)
    b1_msgs = [f["message"] for f in data["findings"] if f["code"] == "B1"]
    assert any("张三" in m for m in b1_msgs)
    assert any("acknowledgements" in m for m in b1_msgs)
    assert any("grant" in m or "42070001" in m for m in b1_msgs)
    assert any("github.com" in m for m in b1_msgs)
    assert any("我们前期" in m for m in b1_msgs)

    clean = tmp_path / "clean_blind.md"
    clean.write_text("# 引言\n\n大型公园边界外300 m内午后气温低于周边街区。\n", encoding="utf-8")
    r_ok = run("audit_report.py", clean, "--blind", "--json")
    assert r_ok.returncode == 0
    assert json.loads(r_ok.stdout)["fail_count"] == 0


# ---------------------------------------------------------------- verify_refs
def test_preview_references_without_network(tmp_path):
    src = ROOT / "evals/academic-report/fixtures/flawed_report.md"
    result = run("verify_refs.py", src, "--preview")
    assert result.returncode == 0 and "某某" in result.stdout and "引言" not in result.stdout
    assert "1 entry" in result.stdout and result.stdout.count("[1]") == 1
    for path in ("docx/report.md", "docx-en/report.md", "latex/refs.bib"):
        result = run("verify_refs.py", ROOT / "examples/academic-report" / path, "--preview")
        assert result.returncode == 0 and "6 entries" in result.stdout, result.stdout
        assert "10.1002/qj.49710845502" in result.stdout
    empty = tmp_path / "empty.md"
    empty.write_text("# References to previous work\nPrivate notes\n", encoding="utf-8")
    result = run("verify_refs.py", empty, "--preview")
    assert result.returncode != 0 and "0/0 OK" not in result.stdout


def test_bibtex_last_field_and_nested_braces(tmp_path):
    import verify_refs as refs
    bib = tmp_path / "papers.bib"
    bib.write_text('@article{x,author="Lee, A",title={Effect in {New York}},year=2024,doi={10.1234/example}}')
    entry, = refs.entries(bib)
    assert "2024" in entry and "10.1234/example" in entry
    assert refs.norm(refs.title_of(entry)) == "effectinnewyork"
    example = ROOT / "examples/academic-report/latex/refs.bib"
    assert all(refs.DOI.search(e) for e in refs.entries(example))


def test_reference_boundaries_and_doi(tmp_path, monkeypatch):
    import verify_refs as refs
    md = tmp_path / "draft.md"
    md.write_text("## References {-}\n[1] Lee A. A paper[J]. Journal, 2021. DOI: 10.1234/a(b).\n"
                  "[2] Wang B. Another paper[J].\nJournal, 2022.\n###附录\nPrivate notes\n")
    entries = refs.entries(md)
    assert len(entries) == 2 and entries[1].endswith("Journal, 2022.")
    seen = []
    monkeypatch.setattr(refs, "get", lambda url: seen.append(url) or {
        "author": [{"family": "Lee"}], "issued": {"date-parts": [[2021]]}, "title": ["A paper"]})
    assert refs.check(entries[0])[0] == "OK"
    assert seen == [refs.API + "/10.1234/a%28b%29"]
    # A coauthor and a year in the DOI must not validate the wrong citation.
    status, _ = refs.check("Wu B, Lee A. A paper[J]. Journal, 2019. DOI: 10.1234/2021.")
    assert "first author" in status and "year" in status
    assert "first author" in refs.check(entries[0].replace("Lee", "Leeman"))[0]


def test_reference_candidates_are_not_confirmed(monkeypatch):
    import verify_refs as refs
    record = {"author": [{"family": "Lee"}], "issued": {"date-parts": [[2021]]}, "title": ["A paper"]}
    monkeypatch.setattr(refs, "get", lambda url: {"items": [record]})
    assert refs.check("Lee A, 2021. A paper[J]. Journal.", use_openalex=False)[0].startswith("MATCH?")
    monkeypatch.setattr(refs, "get", lambda url: {"title": ["A paper"]})
    assert refs.check("Lee A, 2021. A paper[J]. Journal. DOI: 10.1234/a.", use_openalex=False)[0].startswith("CHECK")


def test_verify_refs_preview_json_duplicates_openalex_and_retraction(tmp_path, monkeypatch):
    import json
    import verify_refs as refs

    bib = ROOT / "examples/academic-report/latex/refs.bib"
    res = run("verify_refs.py", bib, "--preview", "--json")
    assert res.returncode == 0, res.stderr
    data = json.loads(res.stdout)
    assert data["mode"] == "preview" and data["count"] == 6 and data["duplicates"] == []

    dup_txt = tmp_path / "dups.txt"
    dup_txt.write_text(
        "[1] Lee A, 2021. Cooling effect of urban parks[J]. Journal, 1: 1-5. DOI: 10.1234/cool.\n"
        "[2] Lee A, 2021. Cooling effect of urban parks[J]. Journal, 1: 1-5. DOI: 10.1234/cool.\n",
        encoding="utf-8",
    )
    dup_res = run("verify_refs.py", dup_txt, "--preview", "--json")
    assert dup_res.returncode == 0
    dup_data = json.loads(dup_res.stdout)
    assert len(dup_data["duplicates"]) >= 1

    monkeypatch.setattr(refs, "get", lambda url: (_ for _ in ()).throw(RuntimeError("not found")))
    monkeypatch.setattr(refs, "get_openalex", lambda url: {
        "title": "A paper",
        "publication_year": 2021,
        "authorships": [{"author": {"display_name": "Alice Lee"}}],
        "primary_location": {"source": {"display_name": "Journal"}},
        "doi": "https://doi.org/10.1234/a",
        "is_retracted": False,
    })
    st, detail = refs.check("Lee A, 2021. A paper[J]. Journal. DOI: 10.1234/a")
    assert st == "OK" and detail.startswith("[OpenAlex] ")

    monkeypatch.setattr(refs, "get_openalex", lambda url: {
        "title": "A paper",
        "publication_year": 2021,
        "authorships": [{"author": {"display_name": "Alice Lee"}}],
        "primary_location": {"source": {"display_name": "Journal"}},
        "doi": "https://doi.org/10.1234/a",
        "is_retracted": True,
    })
    st_ret, _ = refs.check("Lee A, 2021. A paper[J]. Journal. DOI: 10.1234/a")
    assert st_ret == "RETRACTED"
