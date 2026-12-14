"""Run with python -m unittest discover -s tests. No paper PDFs or rendering engine required."""
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from PIL import Image
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "skills" / "academic-ppt" / "scripts"))
import ppt_helpers as H
from audit_deck import thin_panels, overlap_and_overflow
from render_preview import _default_outdir, _prepare_preview


class FigureTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = Path(tmp.name) / "transect.png"
        Image.new("RGB", (2000, 160), "white").save(self.path)
        self.prs = H.new_presentation()
        self.slide = H.add_blank_slide(self.prs)

    def test_same_scale_unequal_regions_and_native_crops(self):
        left, right = H.add_detail_pair(self.slide, self.path,
                                        [(0, 0, .2, 1), (.5, .1, .9, .9)], .5, 3, 12, 1.5)
        self.assertAlmostEqual(left[2] * 2, right[2])
        self.assertAlmostEqual(left[3] * .8, right[3])
        self.assertGreaterEqual(right[0] - left[0] - left[2], .34999)
        self.assertLessEqual(right[0] + right[2], 12.50001)
        out = self.path.with_suffix(".pptx")
        self.prs.save(out)
        a, b = Presentation(out).slides[0].shapes
        self.assertEqual(a.image.blob, self.path.read_bytes())
        self.assertEqual(b.image.blob, a.image.blob)
        self.assertAlmostEqual(a.crop_right, .8)
        self.assertAlmostEqual(b.crop_left, .5)
        self.assertAlmostEqual(b.crop_bottom, .1)
        self.assertAlmostEqual(b.width / b.height, 800 / 128, places=4)

    def test_invalid_crop_rejected_before_placing_either_panel(self):
        for bad in [(0, 0, 0, 1), (0, .5, .9, .4), (-.01, 0, 1, 1), (0, 0, 1.1, 1)]:
            with self.assertRaises(ValueError):
                H.add_detail_pair(self.slide, self.path, [(0, 0, .1, 1), bad], 1, 3, 10, 2)
        self.assertEqual(len(self.slide.shapes), 0)

    def test_later_picture_covers_text_not_the_reverse(self):
        warnings = []
        H.add_textbox(self.slide, 1, 2, 4, .5, "Before", size=18)
        H.add_picture_fit(self.slide, self.path, .5, 2, 12, 1)
        H.add_textbox(self.slide, 6, 2, 4, .5, "After", size=18)
        overlap_and_overflow(self.slide, warnings.append)
        self.assertEqual(len(warnings), 1, warnings)
        self.assertIn("Before", warnings[0])

    def test_preview_cleanup_only_on_changed_input(self):
        folder = self.path.parent
        _prepare_preview(self.path, folder)
        sheet, page, unrelated = [folder / name for name in ("sheet0.png", "page001.png", "page-notes.png")]
        for file in (sheet, page, unrelated):
            file.touch()
        _prepare_preview(self.path, folder)
        self.assertTrue(sheet.exists() and page.exists())
        self.path.write_bytes(b"different")
        _prepare_preview(self.path, folder)
        self.assertFalse(sheet.exists() or page.exists())
        self.assertTrue(unrelated.exists())
        # Default preview directory stays in system temp rather than beside the .pptx
        default_dir = Path(_default_outdir(str(self.path.with_suffix(".pptx"))))
        self.assertNotEqual(default_dir.parent, self.path.parent)
        self.assertEqual(default_dir.parent.name, "academic_ppt_preview")

    def test_first_content_page_is_checked_and_white_space_is_allowed(self):
        prs = H.new_presentation()
        notes = "沿着同一条测线，对照这两个位置的差异。这里仅用于测试版面和读图条件。"
        slide = H.content_slide(prs, "观测", "重复测线", None, notes, section=1)
        H.add_picture_fit(slide, self.path, .5, 2, 12, 1)
        slide = H.content_slide(prs, "观测", "局部位置", None, notes, section=1)
        H.add_picture_fit(slide, self.path, 4, 2, 4, 2, crop=(.3, 0, .5, 1))
        out = self.path.with_suffix(".pptx")
        prs.save(out)
        result = subprocess.run([sys.executable, str(Path(H.__file__).with_name("audit_deck.py")), str(out)],
                                text=True, capture_output=True, check=True)
        self.assertIn("[页1] F17", result.stdout)
        self.assertNotIn("[页2]", result.stdout)

    def test_projection_risk_uses_visible_box(self):
        H.add_picture_fit(self.slide, self.path, .5, .01, 12, .5)
        H.add_picture_fit(self.slide, self.path, .5, 3, 12, 3, crop=(.3, 0, .5, 1))
        self.assertEqual(thin_panels(self.slide, H.W, H.H), [])
        full = H.add_picture_fit(self.slide, self.path, .5, 1.8, 12, 1)
        warnings = thin_panels(self.slide, H.W, H.H)
        self.assertEqual(len(warnings), 1)
        self.assertAlmostEqual(warnings[0][1], full[3] / H.H, places=5)

    def test_hierarchy_punctuation_and_citation_audits(self):
        prs = H.new_presentation()
        notes = "沿着同一条测线，对照这两个位置的差异。这里仅用于测试视觉层次与引用规范检查。"
        s1 = H.content_slide(prs, "地震成像", "破裂是否到达海沟轴?", "据 Kodaira 等 (2012) [1] 图2a 第646页", notes, section=1)
        H.add_picture_fit(s1, self.path, .5, 2.0, 12, 2.2)
        for idx, label in enumerate(("震前海床平坦特征", "震后局部隆起特征", "高分辨率剖面特征", "海沟轴附近残差特征")):
            H.add_textbox(s1, 0.5 + idx * 3.0, 1.75, 2.8, 0.45, label, size=22, bold=True)
        H.add_textbox(s1, 0.5, 6.0, 12.0, 0.5, "正断层附近残差较小，未见大幅错动。", size=24, bold=True, align="c")

        s2 = H.content_slide(prs, "地震成像", "复测显示海沟轴附近存在明显残差", "Kodaira et al. (2012)", notes, section=1)
        H.add_picture_fit(s2, self.path, .5, 2.0, 12, 2.2)
        H.add_textbox(s2, 0.5, 4.4, 8.0, 0.45, "首次复测距主震已有11天，部分变形可能来自震后滑移。", size=17, color=H.THEME["muted"])
        H.ref_slide(prs, ["Kodaira S, No T, Nakamura Y, 2012. Coseismic trench rupture[J]. Nature Geoscience, 5: 646–650."])

        out = self.path.with_suffix(".pptx")
        prs.save(out)
        result = subprocess.run([sys.executable, str(Path(H.__file__).with_name("audit_deck.py")), str(out)],
                                text=True, capture_output=True, check=True)
        self.assertIn("半角标点", result.stdout)
        self.assertIn("引用写法", result.stdout)
        self.assertIn("页脚引用只写", result.stdout)
        self.assertIn("页底大号粗体句", result.stdout)
        self.assertIn("粗体文本块过多", result.stdout)
        self.assertNotIn("[页2] 正文字号偏小", result.stdout)

    def test_stepbar_avoids_logo_and_audit_catches_ai_meta_middot_and_gap(self):
        logo = self.path.with_name("logo.png")
        Image.new("RGB", (400, 120), "white").save(logo)
        panel = self.path.with_name("panel.png")
        Image.new("RGB", (800, 600), "white").save(panel)
        prs = H.new_presentation()
        notes = "这里仅用于测试顶栏校徽避让、假人名元标签、中圆点拼接与图文空沟检测。"

        s_logo = H.content_slide(prs, "地震成像", "顶栏同时放校徽与步骤条不重叠", None, notes, logo=str(logo), section=1)
        H.add_stepbar(s_logo, ["测线位置", "地形差分", "复测剖面", "构造解释"], 1)
        logo_sh = [sh for sh in s_logo.shapes if sh.shape_type == 13][0]
        logo_left = logo_sh.left / H.EMU_IN
        step_rights = [(sh.left + sh.width) / H.EMU_IN for sh in s_logo.shapes
                       if sh.has_text_frame and sh.top / H.EMU_IN < 0.6 and sh.left / H.EMU_IN > 2.0]
        self.assertTrue(step_rights)
        self.assertLessEqual(max(step_rights), logo_left - 0.25)

        H.title_slide(prs, ["测试题目"], "汇报小组：成员A 成员B（第一部分主讲：成员A）",
                      "地震成像 · 钻孔测温 · 动力学模拟 · 深海钻探", venue="课程 · 期末文献精读与课堂展示", notes=notes)
        for _ in range(3):
            sc = H.content_slide(prs, "地震成像 · 破裂是否到达海沟轴", "复测剖面展示海沟轴隆起变形体", None, notes, section=1)
            H.add_picture_fit(sc, panel, 0.5, 2.0, 7.5, 3.0, ha="l")
            H.add_textbox(sc, 9.2, 2.0, 3.6, 3.2,
                          "复测剖面显示沉积楔隆起，注意两期采集系统不同，且复测在震后11天，不排除早期余滑影响。",
                          size=20)
        out = self.path.with_suffix(".pptx")
        prs.save(out)
        result = subprocess.run([sys.executable, str(Path(H.__file__).with_name("audit_deck.py")), str(out)],
                                text=True, capture_output=True, check=True)
        self.assertNotIn("[页1] 文本框重叠", result.stdout)
        self.assertIn("假人名或内部协作元标签", result.stdout)
        self.assertIn("中圆点", result.stdout)
        self.assertIn("静态重复且无右侧步骤递进", result.stdout)
        self.assertIn("水平空沟过大", result.stdout)

    def test_keep_units_superscript_and_cover_banner_bullet_deadspace_audits(self):
        self.assertEqual(H.keep_units("调谐阵 7200 in³"), "调谐阵7200\u00a0in³")
        self.assertEqual(H.keep_units("面积 50 km² 区域"), "面积50\u00a0km²区域")

        logo = self.path.with_name("logo2.png")
        Image.new("RGB", (400, 120), "white").save(logo)
        panel = self.path.with_name("panel2.png")
        Image.new("RGB", (800, 320), "white").save(panel)
        prs = H.new_presentation()
        notes = "这里仅用于测试封面日期区间、顶栏校徽步骤条冲突、小圆点列表与右栏下方大空白检测。"
        H.title_slide(prs, ["测试标题"], "汇报人：张三", "中山大学", date="2026年12月14–29日", notes=notes)

        for idx in range(2):
            s = H.content_slide(prs, "地震成像", "复测剖面展示海沟轴挤压变形", None, notes, logo=str(logo), section=1)
            H.add_stepbar(s, ["测线", "差分", "复测"], idx)
            H.add_picture_fit(s, panel, 0.5, 2.0, 5.2, 2.1, ha="l")
            H.add_picture_fit(s, panel, 0.5, 4.4, 5.2, 2.1, ha="l")
            H.add_textbox(s, 6.1, 2.0, 6.5, 4.5,
                          ["垂向放大2倍，绿线示震前海床", "复测距主震11天，不排除余滑"],
                          size=20, bullets="•")
        out = self.path.with_suffix(".pptx")
        prs.save(out)
        result = subprocess.run([sys.executable, str(Path(H.__file__).with_name("audit_deck.py")), str(out)],
                                text=True, capture_output=True, check=True)
        self.assertIn("封面日期是区间", result.stdout)
        self.assertIn("顶栏同时放了步骤条与右上角校徽", result.stdout)
        self.assertIn("圆形小圆点", result.stdout)
        self.assertIn("右栏文字下方留白过大", result.stdout)

    def test_outline_centered_add_items_and_cross_slide_caption_table_audits(self):
        prs = H.new_presentation()
        notes = "这里测试提纲居中、多样化悬挂分点、跨页盲指、超长图注、底注粘脚与表头单字折行检测。"
        s_out = H.outline_slide(prs, ["背景", "方法", "结果", "结论"], notes=notes)
        head_tb = [sh for sh in s_out.shapes if sh.has_text_frame and sh.text_frame.text.strip() == "汇报提纲"][0]
        # Heading box must be centered inside the 4.3 in left accent panel
        self.assertAlmostEqual((head_tb.left + head_tb.width / 2) / H.EMU_IN, 2.15, places=2)
        self.assertEqual(head_tb.text_frame.paragraphs[0].alignment, 2)  # PP_ALIGN.CENTER

        # Verify native non-round PowerPoint bullets (square/diamond/arrow) + structured column styles
        for idx, (st, items) in enumerate([
            ("square", ["第一条完整要点内容说明", "第二条完整要点内容说明"]),
            ("diamond", ["第一条完整要点内容说明", "第二条完整要点内容说明"]),
            ("num", ["第一条要点内容", "第二条要点内容"]),
            ("stack", [("逆冲解释", "白箭头为主断层"), ("时间边界", "不排除余滑")]),
            ("kv", [("1999年", "震前基线观测"), ("2011年", "震后复测剖面")]),
        ]):
            sc = H.content_slide(prs, "方法", f"分点样式验证 {idx + 1}", None, notes, section=1)
            shapes = H.add_items(sc, 7.0, 2.0, 5.5, 4.0, items, style=st)
            if st in ("square", "diamond"):
                self.assertEqual(len(shapes), 1)
                xml_str = shapes[0]._element.xml
                self.assertIn("buClr", xml_str)
                self.assertIn('char="■"' if st == "square" else 'char="◆"', xml_str)
            else:
                self.assertGreaterEqual(len(shapes), 4)

        # Trigger cross-slide blind reference, oversized caption, footer crowding, and table header orphan wrap
        s_bad = H.content_slide(prs, "结果", "高分辨率剖面显示分支逆断层", "Kodaira et al. (2012)", notes, section=1)
        H.add_textbox(s_bad, 0.5, 5.4, 12.0, 0.7,
                      "对应上页虚线框（仍左陆右海，垂向2:1）；这里故意写一段超过五十个字的冗长图下灰色说明用来测试图下注脚过长检测是否生效并提醒移进讲稿避免满屏灰字。",
                      size=16, color=H.THEME["muted"])
        H.add_textbox(s_bad, 0.5, 6.68, 6.0, 0.32, "底部紧贴页脚的图注文字", size=16, color=H.THEME["muted"])
        H.add_three_line_table(s_bad, [["时期", "CMP间距"], ["1999年", "12.5 m"]],
                               0.5, 2.0, 4.0, 1.5, col_widths=[2.95, 1.05], size=18)
        H.ref_slide(prs, ["Kodaira S, No T, Nakamura Y, 2012. Coseismic trench rupture[J]. Nature Geoscience, 5: 646–650."])

        out = self.path.with_suffix(".pptx")
        prs.save(out)
        result = subprocess.run([sys.executable, str(Path(H.__file__).with_name("audit_deck.py")), str(out)],
                                text=True, capture_output=True, check=True)
        self.assertIn("跨页指向", result.stdout)
        self.assertIn("图下注脚过长", result.stdout)
        self.assertIn("过于贴近页脚", result.stdout)
        self.assertIn("表头(\"CMP间距\")可能单字折行", result.stdout)
        self.assertNotIn("圆形小圆点", result.stdout)


if __name__ == "__main__":
    unittest.main()
