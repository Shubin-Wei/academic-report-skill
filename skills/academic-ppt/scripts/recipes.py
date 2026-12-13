#!/usr/bin/env python3
"""recipes.py — concise API cookbook for ppt_helpers.py (read before writing build_talk.py).

Copy talk_skeleton.py (not this file) as the starting point of <talk>/scripts/build_talk.py.
Every block below is a standalone pattern showing how to call ppt_helpers.py building blocks.
"""
# ---------------------------------------------------------------- 0. Configure & template
# import ppt_helpers as H
# H.configure(accent="00552D", accent2="C55A11", pale="EAF3EE", fig_dir="figures", lang="zh")
# H.configure(header_style="minimal")                      # switch off compact top banner (auto on templates)
# H.configure(lang="en")                                   # switches to Arial and English labels
# H.configure(latin="Source Han Sans SC", ea="思源黑体")    # Linux / Source Han Sans
#
# Using a school/institution template (run inspect_template.py first to get layout & free band):
# H.configure(layout=5, header_top=1.04, footer_y=6.84, fig_dir="figures")  # updates H.TOP / H.BOTTOM
# prs = H.new_presentation("school_template.pptx")         # strips sample slides, sections & group prompts
# prs = H.new_presentation()                               # blank 16:9 white deck

# ---------------------------------------------------------------- 1. Cover, outline & section control
# H.title_slide(prs, ["主标题"], "汇报人：姓名", "学院 / 单位", date="2026 年 12 月",
#               venue="会议名", photo="cover.jpg", logo="logo.png", notes="开场讲稿")
# Optional roadmap, not a list of speaker assignments.
# H.outline_slide(prs, ["破裂范围", "滑动阻力", "动力学机制", "地质约束"], notes="提纲讲稿")
# H.set_section(1)                                         # <=15 min talk: kicker chip only, no divider slide
# H.section_slide(prs, 2, "数据与方法", notes="过渡讲稿")   # >=20 min talk / defence: full-accent divider slide
# H.question_slide(prs, "核心问题？", kicker="结果", notes="停顿引出关键结果")

# ---------------------------------------------------------------- 2. Full-width figure + marks / callout
# s = H.content_slide(prs, "结果", "一句话论断（不超过两行）", "Author et al. (2024)", notes="讲稿")
# fig = H.add_picture_fit(s, "fig01", 0.5, H.TOP, H.W - 1.0, H.BOTTOM - H.TOP, ha="c")
# H.add_mark(s, fig, 0.35, 0.30, 0.55, 0.55, oval=True)    # box/ring in fractions of `fig`
# cx, cy = H.fig_point(fig, 0.12, 0.10)
# H.add_callout(s, cx, cy, 2.5, 0.55, ["关键标注"])
# H.add_leader(s, cx + 1.2, cy + 0.55, *H.fig_point(fig, 0.40, 0.35))

# ---------------------------------------------------------------- 3. Spotlight / partial dim (multi-step figure)
# s = H.content_slide(prs, "结果", "先看局部特征", "Author (2024)", notes="讲稿")
# fig = H.add_picture_fit(s, "fig02", 0.5, H.TOP, H.W - 1.0, H.BOTTOM - H.TOP, ha="c")
# H.add_spotlight(s, fig, 0.0, 0.0, 0.45, 1.0)             # dims everything OUTSIDE (0..0.45)
# H.add_dim(s, fig, 0.32, 0.38, 0.99, 0.84)                # dims ONLY the specified box (keeps axes & legend crisp)

# ---------------------------------------------------------------- 4. Left figure + right table or clean notes
# s = H.content_slide(prs, "数据与方法", "观测设计：12个站点、3年连续记录", None, notes="讲稿")
# fig = H.add_picture_fit(s, "fig_site", 0.5, H.TOP, 7.6, H.BOTTOM - H.TOP, ha="l")
# rx = fig[0] + fig[2] + 0.40  # ALWAYS derive right column from actual placed image width (height-limited figs shrink!)
# H.add_three_line_table(s, [["数据", "数量", "时段"], ["站点", "12 个", "2022–2024"]],
#                        rx, H.TOP + 0.6, H.W - 0.5 - rx, 2.6, col_widths=[2.0, 1.1, 2.0], size=18)
# Or clean bulletless notes vertically centred to the figure (avoid default • dots and bottom dead space):
# notes_paras = [
#     [("样本范围　", {"bold": True, "color": H.THEME["accent"]}), ("n = 120，涵盖 3 个夏季", {})],
#     [("控制变量　", {"bold": True, "color": H.THEME["accent"]}), ("海拔、风速与背景气温", {})],
# ]
# H.add_textbox(s, rx, fig[1], H.W - 0.5 - rx, fig[3], notes_paras, size=20, anchor="m", after=14)
# For two stacked left figures (e.g. before/after), align two separate right textboxes to top fig & bottom fig!

# ---------------------------------------------------------------- 5. Multi-panel figure row (a)(b) + shared line
# s = H.content_slide(prs, "结果", "两组标度关系对比", "Author (2024)", notes="讲稿")
# caps = [
#     [("指标 A ∝ 面积", {}), ("0.55", {"sup": True}), ("（95% CI 0.51–0.58）", {})],
#     [("指标 B ∝ 面积", {}), ("0.38", {"sup": True}), ("（95% CI 0.36–0.41）", {})],
# ]
# figs = H.add_figure_row(s, ["fig_a", "fig_b"], 0.5, H.TOP, H.W - 1.0, H.BOTTOM - H.TOP - 0.52, captions=caps)
# H.add_figure_source(s, figs[0], "Smith (2021)")          # per-figure citation when sources differ
# H.add_textbox(s, 0.5, H.BOTTOM - 0.45, H.W - 1.0, 0.42, "差值 0.17（95% CI 0.12–0.21）",
#               size=20, bold=True, color=H.THEME["accent"], align="c", anchor="m")

# ---------------------------------------------------------------- 6. Flowchart + data trace + stepbar
# steps = ["采集", "质控", "建模", "检验"]
# s = H.content_slide(prs, "方法", "四步处理流程", None, notes="讲稿")
# H.add_flow(s, steps, 0.6, H.TOP + 0.05, H.W - 1.2, box_h=0.75,
#            details=[["1 Hz", "连续记录"], ["剔除异常", "约 6%"], ["25 m 分箱", "指数拟合"], ["交叉验证", "对比模型"]])
# H.add_picture_fit(s, "fig_trace", 0.6, 3.95, H.W - 1.2, H.BOTTOM - 3.95, ha="c")
# On follow-up slides within a section, keep left kicker concise ("1. 地震成像") and put progressive sub-steps
# flush-right; keep the logo on the cover only (stepbar and logo are mutually exclusive on content banners):
# H.add_stepbar(s, steps, 2)

# ---------------------------------------------------------------- 7. Formula (STIX serif) + term blocks + schematic
# eq = H.render_formula_png(r"$\Delta T(d)=\Delta T_\mathrm{max}\,e^{-d/L}$", "figures/eq01.png", fontsize=40)
# s = H.content_slide(prs, "方法", "两参数指数衰减模型", None, notes="讲稿")
# H.add_formula(s, eq, 0.5, H.TOP + 0.15, w=6.6)
# H.add_term(s, 0.5, 3.3, 6.6, "边缘降温", [[("边缘处 ΔT", {}), ("max", {"sub": True})]], head_w=2.2, h=0.85)
# H.add_picture_fit(s, "fig_schematic", 7.4, H.TOP + 0.1, H.W - 7.9, H.BOTTOM - H.TOP - 0.1, ha="r")

# ---------------------------------------------------------------- 8. Three-line comparison table (highlight + bold)
# s = H.content_slide(prs, "结果", "本文方法误差最低且参数可解释", "Author (2024)", notes="讲稿")
# H.add_three_line_table(s, [["模型", "R² ↑", "误差 (°C) ↓", "可解释"],
#                            ["基线", "0.71", "0.42", "是"],
#                            ["本文方法", "0.93", "0.18", "是"]],
#                        0.9, H.TOP + 0.5, 11.5, 3.0, col_widths=[3.5, 2.5, 3.3, 2.2],
#                        highlight_rows=[2], bold_cells=[(2, 1), (2, 2)])

# ---------------------------------------------------------------- 9. Conclusion, references & safe save
# H.conclusion_slide(prs, ["主要发现及范围", "仍需验证的问题"], headline="一句话总括结论", notes="收尾讲稿")
# H.ref_slide(prs, ["作者, 2024. 题名[J]. 期刊, 1(1): 1–10. DOI: ..."])
# print(H.save(prs, "talk.pptx"))                          # records sha256; writes talk_v2.pptx if hand-edited

# ---------------------------------------------------------------- Paper strips / matched details
# Read references/paper-figures.md first. Coordinates refer to the full source image, not the PDF page.
# Use only after checking the source scale, orientation, legend and the selection rationale.
# s = H.content_slide(prs, "地震成像", "海沟轴附近仍有相邻的正负残差", cite, notes)
# overview = H.add_picture_fit(s, "residual", 0.5, H.TOP, H.W - 1, 1.65)
# regions = [(0.20, 0.05, 0.40, 0.47), (0.72, 0.05, 0.92, 0.47)]  # replace with measured fractions
# for region, colour in zip(regions, [H.THEME["accent"], H.THEME["accent2"]]):
#     H.add_mark(s, overview, *region, color=colour, width=1.5, halo=0.5)
# boxes = H.add_detail_pair(s, "residual", regions, 0.5, H.TOP + 2.35, H.W - 1, H.BOTTOM - H.TOP - 2.35)
# for (left, top, width, height), caption in zip(boxes, ["A　正断层附近", "B　海沟轴附近"]):
#     H.add_textbox(s, left, top - 0.48, width, 0.42, caption, size=18, bold=True)
# Add matching A/B labels beside the source boxes in clear space. Keep the scale/legend visible.
