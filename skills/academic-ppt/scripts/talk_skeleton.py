#!/usr/bin/env python3
"""talk_skeleton.py — the starting point of a talk's build script: copy it to <talk>/scripts/build_talk.py.

    python build_talk.py            # run from <talk>/; writes talk.pptx (a new version if talk.pptx was hand-edited)

One block per page, in the order of 大纲.md. See recipes.py for helper patterns (figure groups, flowcharts,
spotlight/add_dim, marks on figures, tables, formulas) and references/design-and-figures.md for the layouts.
"""
import os
import sys

_candidates = [os.environ.get("ACADEMIC_PPT_SCRIPTS", "")] + [
    os.path.expanduser(p) for p in (
        "~/.claude/skills/academic-ppt/scripts",
        "~/.gemini/config/skills/academic-ppt/scripts",
        "~/.agents/skills/academic-ppt/scripts",
        "~/.gemini/skills/academic-ppt/scripts",
        "~/.cursor/skills/academic-ppt/scripts",
        "~/.copilot/skills/academic-ppt/scripts",
        "~/.config/opencode/skills/academic-ppt/scripts",
    )
]
for _d in _candidates:
    if _d and os.path.isdir(_d):
        sys.path.insert(0, _d)
        break
try:
    import ppt_helpers as H  # noqa: E402
except ImportError as e:
    raise SystemExit("找不到 ppt_helpers.py：请设置环境变量 ACADEMIC_PPT_SCRIPTS=<skill-dir>/scripts，"
                     "或把 <skill-dir>/scripts 加进 sys.path") from e

H.configure(fig_dir="figures", lang="zh")  # template: add layout=..., header_top=..., footer_y=... from inspect_template.py
prs = H.new_presentation()                # or H.new_presentation("school_template.pptx")

H.title_slide(prs, ["题目"], "汇报人：", "单位", date="", notes="")
# Optional for short talks.
# H.outline_slide(prs, ["研究背景", "数据与方法", "结果", "结论"], notes="")

H.set_section(1)
s = H.content_slide(prs, "研究背景", "页标题（明确对象或发现）", "Author et al. (2020)", notes="讲稿")
# For narrow figures, plan matched details with recipes.py before fixing the layout.
H.add_picture_fit(s, "fig01", 0.5, H.TOP, H.W - 1.0, H.BOTTOM - H.TOP)

H.conclusion_slide(prs, ["结论一", "结论二"], headline="一句话总括结论", notes="讲稿")
H.ref_slide(prs, ["参考文献条目"])
print(H.save(prs, "talk.pptx"))
