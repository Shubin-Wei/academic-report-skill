"""Clean header, take-home conclusion page, bottom-bold audit and the cue sheet.
Run with python -m unittest discover -s tests. No rendering engine required."""
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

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


if __name__ == "__main__":
    unittest.main()
