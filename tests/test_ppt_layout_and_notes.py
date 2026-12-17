"""Clean header, take-home conclusion page, bottom-bold audit and the cue sheet.
Run with python -m unittest discover -s tests. No rendering engine required."""
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

import pytest
from PIL import Image

SCRIPTS = Path(__file__).resolve().parents[1] / "skills" / "academic-ppt" / "scripts"
sys.path.insert(0, str(SCRIPTS))
import ppt_helpers as H


def run(script, *args):
    return subprocess.run([sys.executable, str(SCRIPTS / script), *map(str, args)],
                          text=True, capture_output=True, check=True).stdout


class LayoutAndNotesTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)
        self.fig = self.dir / "fig.png"
        Image.new("RGB", (900, 600), "white").save(self.fig)
        self.notes = "沿着这条曲线，对照两个公园在三百米处的差异。这里仅用于测试版式与审计。"

    def test_banner_by_default_and_clean_header_gives_the_evidence_more_room(self):
        prs = H.new_presentation()
        self.assertEqual((H.TOP, H.BOTTOM), (1.75, 6.9))
        s = H.content_slide(prs, "结果", "公园 B 的降温范围约为 A 的3.5倍", "Example (2026)", self.notes)
        self.assertTrue(any(sh.top == 0 and sh.width / H.EMU_IN > 13 for sh in s.shapes))

        H.configure(header_style="clean")
        self.addCleanup(H.configure, header_style=None)
        self.assertEqual(H.TOP, 1.40)
        s = H.content_slide(H.new_presentation(), "结果", "公园 B 的降温范围约为 A 的3.5倍", None, self.notes)
        tops = sorted(sh.top / H.EMU_IN for sh in s.shapes)
        self.assertAlmostEqual(tops[0], 0.30, places=2)  # the headline is the first thing on the page
        self.assertFalse([sh for sh in s.shapes if not sh.has_text_frame or not sh.text_frame.text.strip()])

    def test_conclusion_page_puts_the_key_figure_beside_the_points_without_a_bold_closing_line(self):
        prs = H.new_presentation()
        H.title_slide(prs, ["题目"], "汇报人：某某", "单位", notes=self.notes)
        s = H.conclusion_slide(prs, ["公园 B 约357 m，约为 A 的3.5倍", "下一步：用实测剖面检验阈值"],
                               "评估公园降温要同时看边缘降温和衰减距离", figure=self.fig, notes=self.notes)
        pic = [sh for sh in s.shapes if sh.shape_type == 13][0]
        texts = [sh for sh in s.shapes if sh.has_text_frame and len(sh.text_frame.text) > 8 and sh.top / H.EMU_IN > 1.3]
        self.assertGreaterEqual(pic.left, max(t.left + t.width for t in texts))
        bold_low = [sh.text_frame.text for sh in s.shapes if sh.has_text_frame and 5.6 < sh.top / H.EMU_IN < 6.9
                    and any(r.font.bold for p in sh.text_frame.paragraphs for r in p.runs)]
        self.assertEqual(bold_low, [])
        out = self.dir / "concl.pptx"
        H.save(prs, str(out))
        result = run("audit_deck.py", out)
        self.assertIn("FAIL (0)", result)
        self.assertNotIn("页底大号粗体句", result)

    def test_bottom_bold_lines_are_flagged_even_as_questions_or_at_20_pt(self):
        prs = H.new_presentation()
        for text, size in (("同一城市、同一口径下，公园面积能解释多少差异？", 28),
                           ("幂指数差0.17（95% CI 0.12–0.21，有效重采样2000次）", 20)):
            s = H.content_slide(prs, "背景", "已有研究的降温范围从50 m到500 m", None, self.notes)
            H.add_picture_fit(s, self.fig, 0.5, H.TOP, 12.3, 3.8)
            H.add_textbox(s, 0.5, 5.9, 12.3, 0.6, text, size=size, bold=True, align="c")
        H.conclusion_slide(prs, ["公园 B 约357 m", "范围增加更快"], "公园越大，降温延伸越远", notes=self.notes)
        s = prs.slides[-1]
        H.add_textbox(s, 0.6, 6.0, 12.0, 0.6, "Thank you — questions are welcome now", size=28, bold=True, align="c")
        out = self.dir / "bold.pptx"
        prs.save(out)
        result = run("audit_deck.py", out)
        for page in (1, 2, 3):
            self.assertIn(f"[页{page}] 页底大号粗体句", result)

    def test_cue_sheet_lists_time_headline_and_opening_line(self):
        prs = H.new_presentation()
        H.title_slide(prs, ["城市公园的夏季降温范围"], "汇报人：某某", "单位",
                      notes="各位好。知道公园门口比城区低几度，能推算出三百米外的温差吗？今天比较两个量。")
        H.question_slide(prs, "同一城市、同一口径下，公园越大，降温能多延伸多远？",
                         notes="所以今天要回答的问题是：公园越大，降温能多延伸多远？先讲怎么测。")
        s = H.content_slide(prs, "结果", "公园 B 的降温范围约为 A 的3.5倍", None,
                            "回到开头说的三百米。看这条橙色虚线，灰线先降到阈值以下。")
        H.ref_slide(prs, ["示例, 2026. 题名[J]. 期刊名, 1(1): 1–10."])
        out = self.dir / "talk.pptx"
        prs.save(out)
        run("export_notes.py", out, "--cues")
        cues = (self.dir / "提示词.md").read_text(encoding="utf-8")
        self.assertIn("| 1 | 0:00 | 城市公园的夏季降温范围 | 各位好。知道公园门口比城区低几度，能推算出三百米外的温差吗？ |", cues)
        self.assertIn("| 同一城市、同一口径下，公园越大，降温能多延伸多远？ |", cues)
        self.assertIn("| 公园 B 的降温范围约为 A 的3.5倍 | 回到开头说的三百米。看这条橙色虚线，灰线先降到阈值以下。 |", cues)
        self.assertNotIn("参考文献", cues)  # backup pages are not spoken
        self.assertTrue((self.dir / "讲稿.md").exists())

    def test_cue_sheet_skips_banner_escapes_pipes_and_keeps_abbreviations(self):
        prs = H.new_presentation()
        H.set_section(2)
        # Headline shorter than banner kicker ("2. 数据与方法") and containing a pipe character
        H.content_slide(prs, "数据与方法", "A | B", None,
                        "Kodaira et al. 2012 show trench rupture in Fig. 3 clearly. Next we check depth.")
        out = self.dir / "banner_cues.pptx"
        prs.save(out)
        run("export_notes.py", out, "--cues")
        cues = (self.dir / "提示词.md").read_text(encoding="utf-8")
        self.assertIn(r"| 1 | 0:00 | A \| B | Kodaira et al. 2012 show trench rupture in Fig. 3 clearly. |", cues)
        self.assertNotIn("2. 数据与方法", cues)

    def test_add_items_kv_low_not_flagged_as_bottom_banner_and_clean_mode_checks_top_1_4(self):
        prs = H.new_presentation()
        s = H.content_slide(prs, "方法", "三期观测参数对比", None, self.notes, section=2)
        H.add_picture_fit(s, self.fig, 0.5, H.TOP, 5.5, 4.5, ha="l")
        H.add_items(s, 6.4, 4.8, 6.4, 1.8, [
            ("1999年震前基线", "常规地震反射与测深"),
            ("2011年10–11月", "海沟轴高分辨率补测"),
        ], style="kv", size=20, anchor="b")
        out = self.dir / "kv_low.pptx"
        prs.save(out)
        result = run("audit_deck.py", out)
        self.assertNotIn("页底大号粗体句", result)

        H.configure(header_style="clean")
        self.addCleanup(H.configure, header_style=None)
        prs2 = H.new_presentation()
        s2 = H.content_slide(prs2, "结果", "无顶栏模式下检测一点四英寸起始图文空沟", None, self.notes)
        H.add_picture_fit(s2, self.fig, 0.5, H.TOP, 4.8, 3.2, ha="l")
        H.add_textbox(s2, 8.6, H.TOP, 4.2, 3.2,
                      "这里写一段超过二十个字的右侧说明，用来确认无顶栏模式下一点四英寸起点的宽白沟会被正确检出。",
                      size=20)
        out2 = self.dir / "clean_gap.pptx"
        prs2.save(out2)
        result2 = run("audit_deck.py", out2)
        self.assertIn("水平空沟过大", result2)

    def test_audit_flags_empty_cover_fields_and_table_splits_multiline_cells(self):
        prs = H.new_presentation()
        H.title_slide(prs, ["浅部滑移机制"], "汇报人：", "单位：地球物理系", notes=self.notes)
        s = H.content_slide(prs, "结果", "三期测线观测参数对比", None, self.notes)
        tbl_shape = H.add_three_line_table(
            s, [["测线", "时间\n(年)"], ["HD33B", "1999\n2011"]], 0.8, 2.0, 11.7, 2.4,
        )
        # Multi-line header & data cells must split into separate styled paragraphs
        hdr_tf = tbl_shape.table.cell(0, 1).text_frame
        self.assertEqual([p.text for p in hdr_tf.paragraphs], ["时间", "(年)"])
        self.assertTrue(all(p.alignment == hdr_tf.paragraphs[0].alignment for p in hdr_tf.paragraphs))
        self.assertTrue(all(p.runs[0].font.bold for p in hdr_tf.paragraphs))
        out = self.dir / "cover_table.pptx"
        H.save(prs, str(out))
        result = run("audit_deck.py", out)
        self.assertIn('封面信息留空("汇报人：")', result)
        self.assertNotIn('封面信息留空("单位：地球物理系")', result)

    def test_pdf_tools_creates_parent_dir_and_validates_bounds(self):
        try:
            import pymupdf
        except ImportError:
            import fitz as pymupdf
        pdf_path = self.dir / "sample.pdf"
        with pymupdf.open() as doc:
            pg = doc.new_page(width=200, height=300)
            pg.insert_text((20, 40), "Test Figure")
            doc.save(pdf_path)

        nested_out = self.dir / "nested" / "crops" / "fig1.png"
        run("pdf_tools.py", "crop", pdf_path, "1", "0.0", "0.0", "0.5", "0.5", nested_out, "--dpi", "72")
        self.assertTrue(nested_out.exists())

        bad_page = subprocess.run(
            [sys.executable, str(SCRIPTS / "pdf_tools.py"), "crop", str(pdf_path), "2", "0", "0", "1", "1", str(nested_out)],
            text=True, capture_output=True,
        )
        self.assertNotEqual(bad_page.returncode, 0)
        self.assertIn("out of range", bad_page.stderr)

        bad_box = subprocess.run(
            [sys.executable, str(SCRIPTS / "pdf_tools.py"), "crop", str(pdf_path), "1", "0.6", "0.0", "0.4", "0.5", str(nested_out)],
            text=True, capture_output=True,
        )
        self.assertNotEqual(bad_box.returncode, 0)
        self.assertIn("invalid crop box", bad_box.stderr)

        bad_range = subprocess.run(
            [sys.executable, str(SCRIPTS / "pdf_tools.py"), "pages", str(pdf_path), "0", "1"],
            text=True, capture_output=True,
        )
        self.assertNotEqual(bad_range.returncode, 0)
        self.assertIn("invalid page range", bad_range.stderr)

    def test_default_save_and_export_check_leave_no_sidecar_files(self):
        out_dir = self.dir / "clean_delivery"
        out_pptx = out_dir / "talk.pptx"
        prs = H.new_presentation()
        H.title_slide(prs, ["单文件交付测试"], "汇报人：张三", "地球物理系", notes=self.notes)
        saved = H.save(prs, str(out_pptx))
        self.assertEqual(Path(saved), out_pptx)
        self.assertEqual([p.name for p in out_dir.iterdir()], ["talk.pptx"])

        timing = run("export_notes.py", out_pptx, "--check")
        self.assertIn("正文", timing)
        self.assertEqual([p.name for p in out_dir.iterdir()], ["talk.pptx"])

        # Explicit opt-in track_hash=True still protects hand-edited decks
        tracked = self.dir / "tracked.pptx"
        H.save(prs, str(tracked), track_hash=True)
        self.assertTrue((self.dir / "tracked.pptx.sha256").exists())
        tracked.write_bytes(tracked.read_bytes() + b" ")
        saved_v2 = H.save(prs, str(tracked), track_hash=True)
        self.assertEqual(Path(saved_v2).name, "tracked_v2.pptx")

    def test_figure_row_uses_titles_not_ab_letters_and_audit_flags_ab_labels(self):
        prs = H.new_presentation()
        s = H.content_slide(prs, "结果", "两次复测剖面并列对比", None, self.notes)
        H.add_figure_row(s, [str(self.fig), str(self.fig)], 0.5, H.TOP, 12.3, 4.8,
                         titles=["1999年震前", "2011年震后"])
        texts = [sh.text_frame.text.strip() for sh in s.shapes if sh.has_text_frame]
        self.assertIn("1999年震前", texts)
        self.assertIn("2011年震后", texts)
        self.assertNotIn("(a)", texts)
        self.assertNotIn("(b)", texts)
        clean_out = self.dir / "no_ab.pptx"
        H.save(prs, str(clean_out))
        self.assertNotIn("论文式子图编号", run("audit_deck.py", clean_out))

        prs2 = H.new_presentation()
        s2 = H.content_slide(prs2, "结果", "论文式编号应被检出", None, self.notes)
        H.add_figure_row(s2, [str(self.fig), str(self.fig)], 0.5, H.TOP, 12.3, 4.8, letters="ab")
        ab_out = self.dir / "with_ab.pptx"
        H.save(prs2, str(ab_out))
        self.assertIn("论文式子图编号", run("audit_deck.py", ab_out))

    def test_keyword_highlights_inline_and_dict_and_audit_allows_restrained_bold(self):
        prs = H.new_presentation()
        s = H.content_slide(prs, "结果", "浅部滑移幅度与构造响应特征", None, self.notes)
        H.add_picture_fit(s, str(self.fig), 0.5, H.TOP, 6.2, 4.6, ha="l")
        [tb] = H.add_items(
            s, 7.1, H.TOP, 5.7, 4.6,
            [
                "测深见上盘向海水平位移约==50 m==，支撑**浅部巨量滑移**判断",
                "复测距主震仅==11天==，尚不能完全排除早期余滑贡献",
            ],
            style="square",
            size=20,
        )
        p0_runs = [(r.text, bool(r.font.bold), str(r.font.color.rgb)) for r in tb.text_frame.paragraphs[0].runs]
        self.assertIn(("50\u00a0m", True, H.THEME["accent2"]), p0_runs)
        self.assertIn(("浅部巨量滑移", True, H.THEME["accent"]), p0_runs)
        self.assertNotIn("**", tb.text_frame.text)
        self.assertNotIn("==", tb.text_frame.text)

        # 4 num-style items at 20pt each with 1 keyword highlight via dict must NOT trigger body_bold_big
        s2 = H.content_slide(prs, "方法", "四条地震与测深观测约束", None, self.notes)
        H.add_picture_fit(s2, str(self.fig), 0.5, H.TOP, 5.8, 4.8, ha="l")
        shapes = H.add_items(
            s2, 6.7, H.TOP, 6.1, 4.8,
            [
                "1999年基线测线覆盖外缘海沟轴与陆坡趾部",
                "2011年3月复测在主震11天后完成同线采集",
                "主断层倾角约7°且沿弱沉积层向上传播至海底",
                "水深差分给出约50 m向海水平推覆与7 m垂向隆升",
            ],
            style="num",
            size=20,
            highlights={"50 m": "accent2", "主断层": "accent", "1999年基线": "accent", "11天后": "accent2"},
        )
        body_runs = [
            (r.text, bool(r.font.bold), str(r.font.color.rgb))
            for sh in shapes[1::2]
            for p in sh.text_frame.paragraphs
            for r in p.runs
        ]
        self.assertIn(("50\u00a0m", True, H.THEME["accent2"]), body_runs)
        self.assertIn(("主断层", True, H.THEME["accent"]), body_runs)

        H.conclusion_slide(
            prs,
            ["上盘推覆约==50 m==，证实**破裂直达海沟轴**", "下一步需结合岩芯约束滑移摩擦性质"],
            "浅部巨量滑移是2011年海啸异常放大的主因",
            figure=str(self.fig),
            notes=self.notes,
        )
        out = self.dir / "highlights.pptx"
        H.save(prs, str(out))
        result = run("audit_deck.py", out)
        self.assertIn("FAIL (0)", result)
        self.assertNotIn("主体区 ≥20 pt 粗体文本块过多", result)

    def test_audit_catches_colloquial_screen_formulaic_headlines_and_allows_unit_middot(self):
        prs = H.new_presentation()
        headlines = [
            "上盘向海移动约 50 m，主震破裂到达海沟轴了吗？",
            "扣除整体平移后，海沟轴仍有成对的正负残差",
            "海沟轴出现长约 3 km、厚约 350 m 的隆起体",
            "这条测线上的挤压变形支持主震破裂到达海沟轴",
        ]
        for k, h in enumerate(headlines):
            s = H.content_slide(prs, "地震成像", h, None, self.notes)
            H.add_picture_fit(s, str(self.fig), 0.5, H.TOP, 6.0, 4.5, ha="l")
            body = "若靠低热导率为 0.73 W/(m·K)，岩芯实测为 1.14 W/(m·K)" if k == 1 else "海沟轴沉积楔结构对比"
            H.add_textbox(s, 7.0, H.TOP, 5.8, 4.5, body, size=20)
        out = self.dir / "colloq_formulaic.pptx"
        H.save(prs, str(out))
        result = run("audit_deck.py", out)
        self.assertIn("[页1] 屏上文字偏口语化/讲稿腔(了吗？)", result)
        self.assertIn("[页4] 屏上文字偏口语化/讲稿腔(这条)", result)
        self.assertIn("[页1–4] 连续 4 页顶部全为整句结论/设问标题", result)
        self.assertNotIn('中圆点"·"拼接', result)

    def test_audit_fails_giveaways_on_screen_and_in_notes_but_not_parameters(self):
        prs = H.new_presentation()
        s = H.content_slide(prs, "数据与方法", "降温幅度随距离指数衰减", None,
                            "以下是修改后的讲稿（约 60 秒）。根据您提供的资料，大型公园的降温距离更长。")
        H.add_picture_fit(s, str(self.fig), 0.5, H.TOP, 6.0, 4.5, ha="l")
        H.add_textbox(s, 7.0, H.TOP, 5.8, 1.5, "××大学样地 [此处插入图2]", size=20)
        s2 = H.content_slide(prs, "数据与方法", "时间窗长度不改变衰减距离", None, self.notes)
        H.add_picture_fit(s2, str(self.fig), 0.5, H.TOP, 6.0, 4.5, ha="l")
        H.add_textbox(s2, 7.0, H.TOP, 5.8, 1.5, "滑动时间窗（30 s）", size=20)
        out = self.dir / "giveaway.pptx"
        H.save(prs, str(out))
        result = subprocess.run([sys.executable, str(SCRIPTS / "audit_deck.py"), str(out)],
                                text=True, capture_output=True).stdout
        self.assertIn("[页1] 屏上露馅", result)
        self.assertIn("××大学", result)
        self.assertIn("[此处插入图2]", result)
        self.assertIn("[页1] 讲稿露馅", result)
        for hit in ("以下是修改后的", "根据您", "（约 60 秒）"):
            self.assertIn(hit, result)
        self.assertNotIn("[页2] 屏上露馅", result)

    def test_audit_flags_repeated_same_position_slots_and_allows_varied_layouts(self):
        # 1) Cookie-cutter bottom takeaway strip + identical right column across 4 content slides -> WARN
        prs = H.new_presentation()
        H.title_slide(prs, ["同位重复测试"], "汇报人：张三", "地球物理系", notes=self.notes)
        for idx, (head, note_bar) in enumerate([
            ("测线布设概况", "本页小结：测线覆盖海沟轴与外隆"),
            ("震前震后地形差分", "本页小结：海沟轴见明显水平位移"),
            ("重复地震反射剖面", "本页小结：沉积楔前缘出现挤压隆起"),
            ("浅部滑移构造解释", "本页小结：破裂沿弱泥岩层直抵海床"),
        ], 1):
            s = H.content_slide(prs, "结果", head, None, self.notes)
            H.add_picture_fit(s, str(self.fig), 0.5, H.TOP, 6.2, 4.1, ha="l")
            H.add_textbox(s, 7.1, H.TOP, 5.7, 4.1, f"第{idx}组剖面给出稳定的构造响应与边界约束", size=20)
            H.add_textbox(s, 0.5, 6.1, 12.3, 0.55, note_bar, size=18, color=H.THEME["muted"])
        out_bad = self.dir / "repeated_slots.pptx"
        H.save(prs, str(out_bad))
        result_bad = run("audit_deck.py", out_bad)
        self.assertIn("反复出现同位同构内容块", result_bad)
        self.assertIn("页底区", result_bad)
        self.assertIn("右侧区", result_bad)

        # 2) Varied evidence-driven layouts (full figure, table, side-by-side, left-fig+right-text) -> no repeated-slot WARN
        prs2 = H.new_presentation()
        H.title_slide(prs2, ["多样版式测试"], "汇报人：张三", "地球物理系", notes=self.notes)
        s1 = H.content_slide(prs2, "背景", "测线位置与区域构造背景", None, self.notes)
        H.add_picture_fit(s1, str(self.fig), 0.5, H.TOP, 12.3, 4.6)
        H.add_textbox(s1, 0.5, 6.42, 12.3, 0.42, "卫星测深底图与主震震中位置", size=17, color=H.THEME["muted"])

        s2 = H.content_slide(prs2, "方法", "三期观测参数对比", None, self.notes)
        H.add_three_line_table(s2, [["年份", "道间距", "频带"], ["1999", "25 m", "10–60 Hz"]], 0.9, 2.4, 11.5, 2.2)

        s3 = H.content_slide(prs2, "结果", "1999 与 2011 年海沟轴剖面并列对比", None, self.notes)
        H.add_figure_row(s3, [str(self.fig), str(self.fig)], 0.5, H.TOP, 12.3, 4.4, titles=["1999年震前", "2011年震后"])

        s4 = H.content_slide(prs2, "结果", "海沟轴挤压变形支持破裂直抵海沟", None, self.notes)
        H.add_picture_fit(s4, str(self.fig), 0.5, H.TOP, 6.4, 4.8, ha="l")
        H.add_textbox(s4, 7.3, H.TOP, 5.5, 4.8, "主震11天后复测显示前缘逆冲隆起约350 m", size=20)
        out_ok = self.dir / "varied_layouts.pptx"
        H.save(prs2, str(out_ok))
        result_ok = run("audit_deck.py", out_ok)
        self.assertIn("FAIL (0)", result_ok)
        self.assertNotIn("反复出现同位同构内容块", result_ok)


def test_timing_ignores_hidden_and_backup_language(tmp_path):
    from pptx import Presentation
    prs = Presentation()
    for note in ("science " * 130, "备用页" + "字" * 200, "字" * 200):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide.notes_slide.notes_text_frame.text = note
    slide._element.set("show", "false")
    path = tmp_path / "mixed.pptx"
    prs.save(path)
    before = path.read_bytes()
    timing = run("export_notes.py", path, "--check")
    assert "正文 130 词" in timing and "1:00" in timing
    assert "正文 910 字" in run("export_notes.py", path, "--check", "--cpm", "180")
    over = run("export_notes.py", path, "--check", "--minutes", "0.5")
    assert "超时 0:30" in over and "65 词" in over
    assert "余量 1:00" in run("export_notes.py", path, "--check", "--minutes", "2")
    assert path.read_bytes() == before and list(tmp_path.iterdir()) == [path]


def test_backup_audit_and_timing_agree_on_native_and_legacy_markers(tmp_path):
    prs = H.new_presentation()
    H.content_slide(prs, "研究", "实验设计与比较范围", None, "这是一段完整的主讲备注，用来交代实验条件、比较方法以及本次报告所使用的观察指标。")
    q_and_a = H.content_slide(prs, "答疑", "补充材料与方法说明", None, "答疑时补充细节。")
    q_and_a._element.set("show", "false")
    legacy = H.content_slide(prs, "答疑", "补充结果与条件", None, "  [≤ 1:30] 备用页。")
    refs = H.ref_slide(prs, ["Reference example."])
    assert refs._element.get("show") == "0"
    visible = H.ref_slide(prs, ["Reference example."], hidden=False)
    assert visible._element.get("show") is None and legacy._element.get("show") is None
    path = tmp_path / "appendix.pptx"
    prs.save(path)

    assert "FAIL (0)" in run("audit_deck.py", path)
    rows = run("export_notes.py", path, "--check").splitlines()[1:6]
    assert [row.split()[-1] for row in rows] == ["0:00", "备用", "备用", "备用", "备用"]


@pytest.mark.skipif(not (shutil.which("soffice") or shutil.which("libreoffice")), reason="LibreOffice unavailable")
def test_libreoffice_preview_preserves_original_numbers_with_hidden_slides(tmp_path):
    import pymupdf
    from pptx import Presentation
    from render_preview import _render_via_libreoffice

    prs = Presentation()
    for index in range(1, 4):
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        slide.shapes.title.text = f"Slide specimen {index}"
        if index == 2:
            H.hide_slide(slide)
    path = tmp_path / "demo.pptx"
    prs.save(path)
    source = path.read_bytes()
    out = tmp_path / "preview"
    _render_via_libreoffice(str(path), str(out), [2, 3], ["Calibri"])
    with pymupdf.open(out / "demo.pdf") as pdf:
        assert [p.get_text().strip() for p in pdf] == [f"Slide specimen {i}" for i in range(1, 4)]
    assert sorted(p.name for p in out.glob("*.png")) == ["page002.png", "page003.png"]
    assert path.read_bytes() == source


def test_timing_does_not_claim_fit_with_missing_notes(tmp_path):
    from pptx import Presentation
    prs = Presentation()
    prs.slides.add_slide(prs.slide_layouts[6])
    path = tmp_path / "missing.pptx"
    prs.save(path)
    result = run("export_notes.py", path, "--check", "--minutes", "10")
    assert "缺失" in result and "余量" not in result
    for args in [("--minutes", "nan"), ("--cpm", "0"), ("--wpm", "-1"), ("--check", "--stamp")]:
        p = subprocess.run([sys.executable, str(SCRIPTS / "export_notes.py"), str(path), *args],
                           capture_output=True)
        assert p.returncode == 2
    assert list(tmp_path.iterdir()) == [path]


def test_course_talk_with_two_minutes_for_questions():
    deck = SCRIPTS.parents[2] / "evals/academic-ppt/fixtures/talk.pptx"
    timing = run("export_notes.py", deck, "--check", "--minutes", "8", "--cpm", "150")
    assert "1352 字" in timing and "9:01" in timing and "超时 1:01" in timing and "152 字" in timing


def test_slide_text_inspector_and_export_notes_json(tmp_path):
    import json
    deck = SCRIPTS.parents[2] / "evals/academic-ppt/fixtures/talk.pptx"
    hl = run("slide_text.py", deck, "--headlines")
    assert "#01" in hl and "Backup" in hl
    md = run("slide_text.py", deck)
    assert "<!-- Slide 1 -->" in md
    js = json.loads(run("slide_text.py", deck, "--json").strip())
    assert js["file"] == "talk.pptx" and len(js["slides"]) >= 5

    # Table + grouped shape extraction on a synthetic deck
    prs = H.new_presentation()
    s = H.content_slide(prs, "Method", "Synthetic table and group check", None, "Full speaker notes for this slide.")
    H.add_three_line_table(s, [["Metric", "Value"], ["Delta", "2.4 C"]], 0.5, H.TOP, 6.0, 2.0)
    syn = tmp_path / "syn.pptx"
    H.save(prs, str(syn))
    syn_md = run("slide_text.py", syn)
    assert "| Metric | Value |" in syn_md and "| Delta | 2.4 C |" in syn_md

    # export_notes.py --check --minutes 8 --json
    notes_js = json.loads(run("export_notes.py", deck, "--check", "--minutes", "8", "--json"))
    assert notes_js["main_units"] == 1352
    assert notes_js["over_budget_units"] == 152
    assert notes_js["minutes_budget"] == 8.0


def test_audit_flags_leftover_chinese_chrome_in_english_deck(tmp_path):
    import json
    H.configure(lang="en")
    try:
        prs = H.new_presentation()
        H.title_slide(prs, "Urban Park Cooling Across Climate Zones", "汇报人：Alice Smith", "Department of Earth Sciences", "2026-12-17", "Opening speaker notes for the title slide.")
        s = H.content_slide(prs, "Results", "Large parks cool surrounding streets by 2.4 C in summer", None, "Detailed English speaker notes explaining the comparison.")
        H.add_textbox(s, 0.6, H.TOP, 12.0, 2.0, "Mean cooling distance reaches 350 m across 12 parks.", size=24)
        out = tmp_path / "en_chrome.pptx"
        H.save(prs, str(out))
        proc = subprocess.run(
            [sys.executable, str(SCRIPTS / "audit_deck.py"), str(out), "--json"],
            capture_output=True, text=True,
        )
        res = json.loads(proc.stdout)
        assert any("英文汇报屏上残留中文模板词" in w for w in res["warns"]), res["warns"]
    finally:
        H.configure(lang="zh")


if __name__ == "__main__":
    unittest.main()
