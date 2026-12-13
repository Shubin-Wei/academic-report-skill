#!/usr/bin/env python3
"""example_build.py — a complete example talk, to read before writing a build script (start the build script
itself from talk_skeleton.py).

    python example_build.py [OUT_DIR] [--lang zh|en]     # builds OUT_DIR/talk.pptx (default ./example_talk)

An example research talk (spoken notes ~9 min in Chinese, ~5 min in English; remainder for Q&A) on how far city
parks cool their surroundings. The data are simulated and the references are placeholders; they only show how the
helpers fit together. All profile cleaning, 25 m bin fits, threshold reaches, scaling exponents and paired
bootstrap intervals are computed from the same simulated data (with unrounded ratios and guards for extreme
thresholds); the three-model comparison table on slide 8 is explicitly marked illustrative.
"""
import argparse
import os
import sys

import numpy as np

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "skills", "academic-ppt", "scripts"))
import ppt_helpers as H  # noqa: E402

THRESHOLD = 0.3  # °C: cooling smaller than this counts as below threshold (example convention)
BIN_WIDTH = 25.0  # m: mobile-traverse binning resolution


def fmt_thr(v):
    """Consistent compact formatting for THRESHOLD across figures, titles and notes (0.3 -> '0.3', 0.35 -> '0.35')."""
    return f"{float(v):g}"


TEXT = {
    "zh": {
        "font": "Microsoft YaHei",
        "title": ["城市公园的夏季降温范围"], "presenter": "汇报人：某某",
        "affiliation": "某某大学 某某学院", "date": "2026 年 12 月",
        "title_notes": "各位老师、同学好。知道公园门口比城区低几度，能推算出三百米外的温差吗？"
                       "今天用 12 个模拟公园，比较两个量：一个是边缘能凉多少，另一个是这点凉意能维持多远。",
        "parts": ["研究背景", "数据与方法", "结果", "结论"],
        "outline_notes": "汇报分四个部分：为什么关心公园降温，我们怎样清洗数据和建模，测到了什么，以及结论。",
        "map": ("东西向 (km)", "南北向 (km)", "地表温度 (°C)", "比周围低约 {inB:.0f} °C"),
        "bg": ("夏季城区中心比郊区热约 {uhi:.0f} °C，公园是其中的低温区",
               "先看一张模拟的夏季晴天午后卫星地表温度图，用来说明城市热岛和研究动机。城区中心比郊区高约 {uhi:.0f} 摄氏度，"
               "图中的圆圈是 12 个公园，像框出的这个公园，比周围低约 {inB:.0f} 摄氏度。"
               "下面的降温范围则由模拟移动测温剖面估计，回答这种凉意能向外延伸多远。",
               ["卫星地表温度（模拟）· 夏季晴天午后"]),
        "gap": ("已有研究的降温范围从 50 m 到 500 m，测量口径各不相同",
                "已有研究给出的降温范围差别很大，少的五十米，多的五百米。但这三项研究能直接比较吗？"
                "它们的背景温度取法、距离从哪里算起、以多大的温差算作降温都不一样，所以仅凭这三个范围，"
                "说不清差异来自公园本身还是测量口径。这里用同一座城市、同一套口径模拟 12 个大小不同的公园。",
                [["研究", "城市", "公园数", "降温范围 (m)"],
                 ["示例甲等 (2019)", "城市 A", "8", "50–150"],
                 ["示例乙和示例丙 (2021)", "城市 B", "21", "100–500"],
                 ["Example et al. (2022)", "城市 C", "15", "60–420"]],
                "同一城市、同一口径下，公园面积能解释多少差异？",
                "示例甲等 (2019)；示例乙和示例丙 (2021)；Example et al. (2022)"),
        "sites": ("公园", "移动观测剖面", "气象站"),
        "site": ("拟议观测设计：12 个公园、48 条移动剖面、3 个气象站",
                 "这是拟议的观测设计，覆盖城区中心约十二乘八公里的范围：12 个公园从 2 公顷到 60 公顷，"
                 "计划每个公园沿四个方向各测一条到 800 米的移动气温剖面，配 3 个背景气象站，设定为夏季晴天午后。"
                 "为了演示分析流程，本示例为公园 A 和 B 生成了完整的逐秒模拟剖面，其余 10 个公园直接按同口径生成参数。",
                 [["数据（拟议设计）", "数量", "时段 / 间隔"], ["移动气温剖面", "48 条", "14 个晴天午后"],
                  ["气象站", "3 个", "逐 10 min"], ["公园边界", "12 个", "2–60 公顷"]]),
        "flow": ("每条剖面经稳健质控和 25 m 平均，再拟合指数衰减",
                 "数据处理分四步。先获取逐秒移动气温读数；再用同距离中位数减三倍稳健标准差剔除偏暖异常点，公园 B 这条剖面"
                 "剔除约百分之{remB:.0f}（实测中常见于停车暴晒或靠近空调外机）；随后按每 25 米取平均并拟合指数衰减，"
                 "下方黑线就是直接用绿点拟合的结果；最后对比候选模型并汇总 12 个公园的参数。",
                 ["移动观测", "质量控制", "衰减拟合", "模型选择"],
                 [["车载温度计", "每秒 1 次"], ["剔除偏暖异常", "公园 B 约 {remB:.0f}%"], ["每 25 m 平均", "拟合指数衰减"],
                  ["对比候选模型", "汇总 12 个公园"]]),
        "traverse": ("保留读数", "质控剔除点", "每 25 m 平均", "绿点拟合", "降温幅度 (°C)"),
        "method": ("降温幅度随距离按指数衰减，两个参数分别描述强度和范围",
                   "我们把降温幅度定义为背景气温减去当地气温，数值越大越凉。指数衰减模型只有两个有物理意义的参数："
                   "边缘降温决定起点有多凉，衰减距离决定曲线向外下降得多快。降温在远处只是慢慢接近零，没有自然的终点，"
                   "所以本示例约定降到 {thr_s} 摄氏度时的距离作为降温范围；换一个阈值，范围会跟着变。"),
        "terms": [("边缘降温", [[("公园边缘处的 ΔT", {}), ("max", {"sub": True})]]),
                  ("衰减距离", [[("降到约 1/3 处的距离 ", {}), ("L", {"italic": True})]]),
                  ("降温范围", [[("降到 {thr_s} °C 处的距离", {})]])],
        "model_fig": ("距离 d (m)", "降温幅度 (°C)", "降温范围", "阈值 {thr_s} °C"),
        "table_head": ("指数衰减给出可解释参数，交叉验证误差略高于随机森林（示意）",
                       "为什么选指数衰减而不是黑箱模型？在这张示意表里，随机森林的交叉验证误差比指数衰减低 0.02 摄氏度，"
                       "但它给不出边缘降温和衰减距离这样能在公园之间直接比较的参数。这里要比较的是衰减距离和阈值范围，"
                       "所以我们选择能直接估算这两个参数的指数衰减模型。",
                       [["模型（示意）", "拟合优度 R²", "交叉验证误差 (°C)", "参数可解释"], ["线性", "0.71", "0.42", "是"],
                        ["指数衰减", "0.93", "0.18", "是"], ["随机森林", "0.95", "0.16", "否"]],
                       "示意数据（说明取舍）"),
        "question": ("40 公顷的公园比 5 公顷的，降温能多延伸多远？",
                     "直觉上公园越大越凉，但凉意能延伸多远并不清楚。下面先看两个典型公园：5 公顷的公园 A 和 40 公顷的公园 B。"),
        "profile": ("距公园边缘的距离 (m)", "降温幅度 (°C)", "公园 {name}（{area:.0f} 公顷），R² = {r2:.2f}",
                    "点：25 m 分箱均值；线：指数拟合", "约 {reach} m", "300 m"),
        "near": ("公园 A、B 边缘的降温幅度分别约为 {dA:.1f} °C 和 {dB:.1f} °C",
                 "先看公园边缘 200 米以内。点是质控后的 25 米分箱均值，线是用这些均值拟合的指数衰减。两条线都在零米处最高，"
                 "拟合得到的边缘降温，公园 A 约 {dA:.1f} 摄氏度，公园 B 约 {dB:.1f} 摄氏度。"
                 "那么离开边缘、走到三百米外，两者的差别有多大？"),
        "far": {
            "both": ("按 {thr_s} °C 阈值，公园 B 降温约 {RB} m，约为 A（{RA} m）的 {ratio:.1f} 倍",
                     "回到开头说的 300 米。看这条橙色虚线，灰线在约 {RA} 米就降到 {thr_s} 摄氏度以下，绿线到约 {RB} 米才穿过去，"
                     "约为公园 A 的 {ratio:.1f} 倍。所以走到 300 米，按这个标准，A 早已低于阈值，B 仍在阈值以上。"
                     "把另外 10 个公园也放进来，面积和降温范围的关系还在吗？"),
            "a_short": ("按 {thr_s} °C 阈值，公园 B 降温约 {RB} m，A 不足一个 25 m 分箱",
                        "把阈值提高到 {thr_s} 摄氏度后，公园 A 的拟合范围只有约 {RA_raw:.1f} 米，小于 25 米分箱分辨率，"
                        "因此不计算倍数；公园 B 仍延伸到约 {RB} 米。下面看其余公园在这一阈值下的整体情况。"),
            "a_below": ("按 {thr_s} °C 阈值，公园 A 在起点已低于阈值，公园 B 约 {RB} m",
                        "把阈值提高到 {thr_s} 摄氏度后，公园 A 在边缘处的降温就已低于阈值，不存在过线交点，无法比较范围倍数；"
                        "公园 B 仍在约 {RB} 米处降到阈值。下面看全部公园在这一阈值下的整体情况。"),
            "none": ("按 {thr_s} °C 阈值，公园 A 与 B 均低于阈值或不足一个 25 m 分箱",
                     "在 {thr_s} 摄氏度的阈值下，公园 A 和 B 在边缘处均低于阈值或拟合范围小于 25 米分箱分辨率，无法比较范围。"),
        },
        "scale_labels": ("公园面积 (公顷)", "降温范围 (m)", "边缘降温 (°C)"),
        "scale": {
            "pos": ("{n_valid} 个有效模拟公园中，降温范围和边缘降温都随面积增加，范围增加得更快",
                    "把{scope_zh}放在一起，横纵轴都取对数，直线斜率就是幂指数。在这组模拟数据中，面积翻倍对应降温范围增幅约 {pb:.0f}%，"
                    "边缘降温增幅约 {pc:.0f}%。按公园配对重采样 {n_boot} 次，图下给出结果：幂指数差约 {dbc:.2f}，"
                    "95% 置信区间不含零，反映本例重采样下范围随面积上升得比边缘降温更快。"),
            "zero": ("{n_valid} 个有效模拟公园中，范围与边缘降温的幂指数差未能区分于零",
                     "把{scope_zh}放在一起，横纵轴都取对数。在这组模拟数据中，面积翻倍对应范围增幅约 {pb:.0f}%，"
                     "边缘降温增幅约 {pc:.0f}%。按公园配对重采样 {n_boot} 次，幂指数差约 {dbc:.2f}，95% 置信区间跨过零，"
                     "说明在这组数据里还不能判断两者谁随面积增加得更快。"),
            "neg": ("{n_valid} 个有效模拟公园中，边缘降温随面积增加得比降温范围更快",
                    "把{scope_zh}放在一起，横纵轴都取对数。按公园配对重采样 {n_boot} 次，幂指数差约 {dbc:.2f}，"
                    "95% 置信区间全在零以下，说明在这组模拟数据里边缘降温随面积增加得比降温范围更快。"),
            "insuff": ("按 {thr_s} °C 阈值仅 {n_valid}/{n_total} 个公园有效，不足以估计幂指数区间",
                       "在 {thr_s} 摄氏度的阈值下，只有 {n_valid} 个公园在边缘处高于阈值，其余 {n_excl} 个被排除；"
                       "有效样本不足或重采样退化，无法可靠估计幂指数及其置信区间。"),
        },
        "scale_caps": [("降温范围 ∝ 面积", "{b:.2f}", "（95% CI {blo:.2f}–{bhi:.2f}）"),
                       ("边缘降温 ∝ 面积", "{c:.2f}", "（95% CI {clo:.2f}–{chi:.2f}）")],
        "scale_diff": "幂指数差 {dbc:.2f}（95% CI {dlo:.2f}–{dhi:.2f}，有效重采样 {n_boot} 次{excl_zh}）",
        "scale_insuff": "仅 {n_valid}/{n_total} 个公园高于 {thr_s} °C 阈值，样本不足，停止幂指数区间估计",
        "cite": "示例 (2026)",
        "concl": {
            "pos": ("公园越大，降温延伸越远，边缘降温增加较慢",
                    ["{ab_bullet_zh}",
                     "幂指数差 {dbc:.2f}（95% CI {dlo:.2f}–{dhi:.2f}，n = {n_valid}/{n_total}），范围增加更快",
                     "指数衰减给出边缘降温与衰减距离，可按设定阈值估算降温范围"],
                    "回到开头的问题，只知道门口的温差还不够，还得知道它沿途衰减得有多快。{ab_note_zh}"
                    "在这组模拟数据里，面积翻倍对应范围增幅约 {pb:.0f}%，边缘降温增幅约 {pc:.0f}%。"
                    "模拟设定为晴天午后，换一个阈值，降温范围也会跟着变。请各位老师批评指正。"),
            "zero": ("按当前模拟数据，两个指标的幂指数差未区分于零",
                     ["{ab_bullet_zh}",
                      "幂指数差 {dbc:.2f}（95% CI {dlo:.2f}–{dhi:.2f}，n = {n_valid}/{n_total}），区间跨过零",
                      "指数衰减给出边缘降温与衰减距离，可按设定阈值估算降温范围"],
                     "回到开头的问题，{ab_note_zh}在这组模拟数据里，范围与边缘降温的幂指数差为 {dbc:.2f}，置信区间跨过零，"
                     "还不能判断哪个增加得更快。模拟设定为晴天午后，换一个阈值，降温范围也会跟着变。请各位老师批评指正。"),
            "neg": ("按当前模拟数据，边缘降温随面积增加得比降温范围更快",
                    ["{ab_bullet_zh}",
                     "幂指数差 {dbc:.2f}（95% CI {dlo:.2f}–{dhi:.2f}，n = {n_valid}/{n_total}），边缘降温更快",
                     "指数衰减给出边缘降温与衰减距离，可按设定阈值估算降温范围"],
                    "回到开头的问题，{ab_note_zh}在这组模拟数据里，边缘降温随面积增加得比降温范围更快。"
                    "模拟设定为晴天午后，换一个阈值，降温范围也会跟着变。请各位老师批评指正。"),
            "insuff": ("在 {thr_s} °C 阈值下有效公园仅 {n_valid}/{n_total} 个，无法外推面积标度律",
                       ["{ab_bullet_zh}",
                        "仅 {n_valid}/{n_total} 个公园在边缘处高于 {thr_s} °C 阈值，无法可靠估计幂指数区间",
                        "指数衰减给出边缘降温与衰减距离，阈值过高时需改用绝对温差比较"],
                       "回到开头的问题，{ab_note_zh}当阈值提高到 {thr_s} 摄氏度时，多数公园在边缘处就已低于阈值，"
                       "有效样本不足，无法可靠估计幂指数区间。请各位老师批评指正。"),
        },
        "ab_bullet": {
            "both": "按 {thr_s} °C 阈值，公园 B 约 {RB} m，约为 A（{RA} m）的 {ratio:.1f} 倍",
            "a_short": "按 {thr_s} °C 阈值，公园 B 约 {RB} m，A 约 {RA_raw:.1f} m（低于 25 m 分箱）",
            "a_below": "按 {thr_s} °C 阈值，公园 B 约 {RB} m，A 在起点已低于阈值",
            "none": "按 {thr_s} °C 阈值，公园 A 与 B 均低于阈值或不足 25 m 分箱",
        },
        "ab_note": {
            "both": "按 {thr_s} 摄氏度的标准，公园 A 和 B 的降温范围分别约 {RA} 米和 {RB} 米，走到 300 米时 A 已低于阈值而 B 仍在阈值以上。",
            "a_short": "按 {thr_s} 摄氏度的标准，公园 A 的范围不足一个 25 米分箱，公园 B 约 {RB} 米，这里不报倍数。",
            "a_below": "按 {thr_s} 摄氏度的标准，公园 A 在起点就低于阈值，公园 B 约 {RB} 米，无法比较倍数。",
            "none": "按 {thr_s} 摄氏度的标准，公园 A 和 B 均低于阈值或不足一个 25 米分箱。",
        },
        "refs": ["示例, 2026. 示例汇报的模拟数据[DS].",
                 "示例甲, 示例乙, 示例丙, 2019. 题名[J]. 期刊名, 1(1): 1–10.",
                 "示例乙, 示例丙, 2021. 题名[J]. 期刊名, 2(3): 11–20.",
                 "Example A, Example B, Example C, et al., 2022. Title of the article[J]. Journal Name, 3(4): 21–30."],
    },
    "en": {
        "font": "Arial",
        "title": ["How Far City Parks Cool in Summer"], "presenter": "Presenter Name",
        "affiliation": "Department, University", "date": "December 2026",
        "title_notes": "Good morning. If you know how cool a park is at its gate, can you tell the cooling 300 metres "
                       "away? Using twelve simulated parks, I compare two quantities: how cool the edge is, and how far "
                       "that cooling reaches.",
        "parts": ["Background", "Data and methods", "Results", "Conclusions"],
        "outline_notes": "The talk has four parts: why park cooling matters, how we clean and model the profiles, "
                         "what we found, and the conclusions.",
        "map": ("East (km)", "North (km)", "Surface temperature (°C)", "≈ {inB:.0f} °C cooler"),
        "bg": ("Summer city centres are {uhi:.0f} °C hotter than suburbs; parks are cool islands",
               "This simulated satellite surface-temperature map motivates the question: the centre is about {uhi:.0f} "
               "degrees hotter than the suburbs, and each park is a cool island — the marked park is about {inB:.0f} "
               "degrees cooler. The cooling reaches below come from simulated mobile air-temperature traverses.",
               ["Simulated satellite surface temperature, clear summer afternoon"]),
        "gap": ("Reported cooling distances vary from 50 to 500 m by study",
                "Earlier studies report cooling distances from fifty to five hundred metres. But can these three be "
                "compared? They take the background temperature differently, measure distance from different "
                "starting points and use different thresholds, so the ranges alone cannot tell whether the "
                "difference comes from the parks or from the methods. Here we simulate twelve parks of different sizes "
                "in one city under one definition.",
                [["Study", "City", "Parks", "Cooling distance (m)"],
                 ["Shiyi et al. (2019)", "City A", "8", "50–150"],
                 ["Shier and Shisan (2021)", "City B", "21", "100–500"],
                 ["Example et al. (2022)", "City C", "15", "60–420"]],
                "With one city and one definition, how much does park area explain?",
                "Shiyi et al. (2019); Shier and Shisan (2021); Example et al. (2022)"),
        "sites": ("Park", "Mobile profile", "Weather station"),
        "site": ("Proposed design: 12 parks, 48 mobile profiles, 3 weather stations",
                 "This is the proposed study design across twelve by eight kilometres: twelve parks from 2 to 60 "
                 "hectares, four 800-metre mobile air-temperature profiles per park, and three weather stations on "
                 "clear summer afternoons. To demonstrate the workflow, this script simulates full one-hertz traverses "
                 "for parks A and B and generates consistent parameters for the other ten parks.",
                 [["Data (proposed)", "Count", "Period"], ["Mobile air profiles", "48", "14 afternoons"],
                  ["Weather stations", "3", "Every 10 min"], ["Park outlines", "12", "2–60 ha"]]),
        "flow": ("We fit the decay curve to cleaned data in 25 m bins",
                 "Processing has four steps. We start from one-hertz mobile air readings, drop warm outliers more than "
                 "three robust standard deviations below the bin median — about {remB:.0f} percent in park B's profile "
                 "(in real traverses these happen when a car stops in sunlight or near air-conditioning outlets) — then "
                 "average every 25 metres and fit exponential decay directly to those green points before summarizing "
                 "parameters across all twelve parks.",
                 ["Measure", "Clean", "Fit", "Compare"],
                 [["Car sensor", "1 per second"], ["Drop warm spikes", "Park B ≈ {remB:.0f}%"], ["25 m means", "fit decay"],
                  ["Illustrative table", "12 parks"]]),
        "traverse": ("Kept readings", "Flagged by QC", "25 m means", "Fit to means", "Cooling (°C)"),
        "method": ("Two parameters describe how cooling decays with distance",
                   "We define cooling as background minus local air temperature. Exponential decay has two physical "
                   "parameters: edge cooling sets the starting level, and decay length controls how fast the curve "
                   "falls away. Because the curve only approaches zero, we define reach where cooling crosses {thr_s} "
                   "degrees; changing the threshold changes the reach."),
        "terms": [("Edge cooling", [[("ΔT", {}), ("max", {"sub": True}), (" at the park edge", {})]]),
                  ("Decay length", [[("L", {"italic": True}), (": falls to about 1/3", {})]]),
                  ("Reach", [[("falls to {thr_s} °C", {})]])],
        "model_fig": ("Distance d (m)", "Cooling (°C)", "Reach", "Threshold {thr_s} °C"),
        "table_head": ("Decay model trades slight CV error for interpretable parameters",
                       "Why exponential decay rather than a black-box model? In this illustrative table, the random "
                       "forest has a cross-validation error 0.02 degrees lower, but gives no decay length to compare "
                       "across parks. Because our question is about decay length and threshold reach, we choose "
                       "exponential decay.",
                       [["Model (illustrative)", "R²", "CV error (°C)", "Interpretable"], ["Linear", "0.71", "0.42", "Yes"],
                        ["Exponential decay", "0.93", "0.18", "Yes"], ["Random forest", "0.95", "0.16", "No"]],
                       "Illustrative values: CV error vs. interpretability"),
        "question": ("Does a 40 ha park cool much farther than a 5 ha park?",
                     "One expects larger parks to be cooler, but how far the cooling reaches is less clear. "
                     "Two typical parks first: park A of 5 hectares and park B of 40."),
        "profile": ("Distance from park edge (m)", "Cooling (°C)", "Park {name} ({area:.0f} ha), R² = {r2:.2f}",
                    "Dots: 25 m bin means; lines: fits", "≈ {reach} m", "300 m"),
        "near": ("At the edge, parks A and B are {dA:.1f} °C and {dB:.1f} °C cooler",
                 "Look first within 200 metres of the edge. Dots are cleaned 25-metre bin means, lines the exponential "
                 "decay fitted to them. Fitted edge cooling is about {dA:.1f} degrees for park A and {dB:.1f} for "
                 "park B. What happens by the time we reach 300 metres?"),
        "far": {
            "both": ("At {thr_s} °C, park B cools to {RB} m, about {ratio:.1f}× park A ({RA} m)",
                     "Back to 300 metres. Along the {thr_s}-degree dashed line, the grey curve drops below threshold "
                     "around {RA} metres while the green curve stays above it until about {RB} metres — roughly "
                     "{ratio:.1f} times as far. At 300 metres, park A is already below threshold while park B is still "
                     "above it. Does this pattern hold across all twelve parks?"),
            "a_short": ("At {thr_s} °C, park B cools to {RB} m; park A is below one 25 m bin",
                        "At a {thr_s}-degree threshold, park A's fitted reach is only {RA_raw:.1f} metres — below the "
                        "25-metre bin width — so we do not report a ratio; park B still reaches about {RB} metres."),
            "a_below": ("At {thr_s} °C, park A is already below threshold at the edge; park B reaches {RB} m",
                        "At {thr_s} degrees, park A is already below threshold at zero metres, so there is no crossing "
                        "and no reach ratio; park B crosses at about {RB} metres."),
            "none": ("At {thr_s} °C, both parks A and B are below threshold or under one 25 m bin",
                     "At {thr_s} degrees, both parks A and B are below threshold at the edge or under the 25-metre bin "
                     "width, so no reach comparison is reported."),
        },
        "scale_labels": ("Park area (ha)", "Reach (m)", "Edge cooling (°C)"),
        "scale": {
            "pos": ("In {n_valid} valid simulated parks, reach grows faster than edge cooling",
                    "In these simulated data ({scope_en}) on log axes, doubling area adds about {pb:.0f} percent to "
                    "reach and {pc:.0f} percent to edge cooling. Across {n_boot} paired resamples of the parks, the "
                    "exponent difference is {dbc:.2f} with a 95 percent interval excluding zero."),
            "zero": ("Across {n_valid} valid simulated parks, the exponent difference crosses zero",
                     "In these simulated data ({scope_en}) on log axes, doubling area adds about {pb:.0f} percent to "
                     "reach and {pc:.0f} percent to edge cooling. Across {n_boot} paired resamples, the exponent "
                     "difference is {dbc:.2f} with a 95 percent interval crossing zero."),
            "neg": ("Across {n_valid} valid simulated parks, edge cooling grows faster than reach",
                    "In these simulated data ({scope_en}) on log axes, {n_boot} paired resamples give an exponent "
                    "difference of {dbc:.2f} with its 95 percent interval below zero."),
            "insuff": ("At {thr_s} °C only {n_valid}/{n_total} parks are valid — too few for scaling CIs",
                       "At {thr_s} degrees only {n_valid} of {n_total} parks exceed the threshold at the edge, so "
                       "power-law intervals cannot be estimated reliably."),
        },
        "scale_caps": [("Reach ∝ area", "{b:.2f}", " (95% CI {blo:.2f}–{bhi:.2f})"),
                       ("Edge ∝ area", "{c:.2f}", " (95% CI {clo:.2f}–{chi:.2f})")],
        "scale_diff": "Exponent difference {dbc:.2f} (95% CI {dlo:.2f}–{dhi:.2f}, {n_boot} paired resamples{excl_en})",
        "scale_insuff": "Only {n_valid}/{n_total} parks exceed {thr_s} °C at the edge — scaling CI omitted",
        "cite": "Example (2026)",
        "concl": {
            "pos": ("Larger parks cool farther; their edge cooling grows more slowly",
                    ["{ab_bullet_en}",
                     "Exponent difference {dbc:.2f} (95% CI {dlo:.2f}–{dhi:.2f}, n = {n_valid}/{n_total}): reach grows faster",
                     "Exponential decay gives edge cooling and decay length to estimate reach at any threshold"],
                    "Back to the opening question: knowing the cooling at the gate is not enough without knowing how "
                    "fast it decays. {ab_note_en} In these simulated data, doubling area adds about {pb:.0f} percent "
                    "to reach and {pc:.0f} percent to edge cooling. The simulation assumes clear afternoons, and "
                    "changing the threshold changes the reach. Thank you, questions welcome."),
            "zero": ("In these simulated data, the exponent difference is indistinguishable from zero",
                     ["{ab_bullet_en}",
                      "Exponent difference {dbc:.2f} (95% CI {dlo:.2f}–{dhi:.2f}, n = {n_valid}/{n_total}), crossing zero",
                      "Exponential decay gives edge cooling and decay length to estimate reach at any threshold"],
                     "Back to the opening question: {ab_note_en} In these simulated data, the exponent difference is "
                     "{dbc:.2f} with an interval crossing zero. Changing the threshold changes the reach. Thank you."),
            "neg": ("In these simulated data, edge cooling grows faster than reach",
                    ["{ab_bullet_en}",
                     "Exponent difference {dbc:.2f} (95% CI {dlo:.2f}–{dhi:.2f}, n = {n_valid}/{n_total}): edge faster",
                     "Exponential decay gives edge cooling and decay length to estimate reach at any threshold"],
                    "Back to the opening question: {ab_note_en} Edge cooling grows faster with area than reach in "
                    "these simulated data. Thank you, questions welcome."),
            "insuff": ("At {thr_s} °C only {n_valid}/{n_total} parks exceed threshold — no scaling law",
                       ["{ab_bullet_en}",
                        "Only {n_valid}/{n_total} parks exceed {thr_s} °C at the edge; scaling CIs omitted",
                        "At high thresholds, compare absolute cooling rather than threshold reach"],
                       "Back to the opening question: {ab_note_en} Too few parks exceed {thr_s} degrees at the edge "
                       "to estimate scaling intervals reliably. Thank you, questions welcome."),
        },
        "ab_bullet": {
            "both": "At {thr_s} °C, park B cools to {RB} m, about {ratio:.1f}× park A ({RA} m)",
            "a_short": "At {thr_s} °C, park B cools to {RB} m; park A is {RA_raw:.1f} m (< 25 m bin)",
            "a_below": "At {thr_s} °C, park B cools to {RB} m; park A is below threshold at the edge",
            "none": "At {thr_s} °C, both parks A and B are below threshold or under one 25 m bin",
        },
        "ab_note": {
            "both": "At the {thr_s}-degree threshold, parks A and B reach about {RA} and {RB} metres, so by 300 metres A is below threshold while B is still above.",
            "a_short": "At {thr_s} degrees, park A's reach is under one 25-metre bin while park B reaches {RB} metres, so no ratio is quoted.",
            "a_below": "At {thr_s} degrees, park A is already below threshold at the edge while park B reaches {RB} metres.",
            "none": "At {thr_s} degrees, both parks are below threshold or under one 25-metre bin.",
        },
        "refs": ["Example. (2026). Simulated data for the example talk [Data set].",
                 "Example, A., Example, B., Example, C., & Example, D. (2022). Title of the article. Journal Name, "
                 "3(4), 21–30.",
                 "Shier, A., & Shisan, B. (2021). Title of the article. Journal Name, 2(3), 11–20.",
                 "Shiyi, A., Shier, B., & Shisan, C. (2019). Title of the article. Journal Name, 1(1), 1–10."],
    },
}

GREY, GREEN, ORANGE, INK = "#8A939E", "#00552D", "#C55A11", "#1F1F1F"


# ---------------------------------------------------------------- simulated data and fits
def fit_decay(d, y):
    """Least-squares fit of y = a exp(-d / L): grid over L, a solved exactly for each L. Returns a, L, R²."""
    best = None
    for L in np.arange(20, 600, 1.0):
        e = np.exp(-d / L)
        a = (y @ e) / (e @ e)
        sse = np.sum((y - a * e) ** 2)
        if best is None or sse < best[0]:
            best = (sse, a, L)
    sse, a, L = best
    return a, L, 1 - sse / np.sum((y - y.mean()) ** 2)


def fit_power(x, y):
    """y = k x^p fitted on log axes: exponent p and factor k."""
    p, c = np.polyfit(np.log(x), np.log(y), 1)
    return p, np.exp(c)


def reach_from_params(dT, L, threshold):
    """Distance where dT * exp(-d / L) falls to `threshold` (0 where edge cooling is already <= threshold)."""
    dT = np.asarray(dT, float)
    L = np.asarray(L, float)
    return np.where(dT > threshold, L * np.log(np.maximum(dT / threshold, 1.0)), 0.0)


def _simulate_traverse(rng, area, amp, L, threshold):
    """Simulate one 1-Hz mobile traverse with warm spikes, apply data-driven robust QC (below bin median by > 3 MAD),
    average into 25 m bins, and fit exponential decay directly to the resulting bin means."""
    d_raw = np.sort(rng.uniform(0, 800, 700))
    y_raw = amp * np.exp(-d_raw / L) + rng.normal(0, 0.25, d_raw.size)
    injected = rng.choice(d_raw.size, 40, replace=False)
    y_raw[injected] -= rng.uniform(1.0, 2.0, injected.size)  # warm spikes -> lower cooling
    edges = np.arange(0, 801, BIN_WIDTH)
    bin_idx = np.clip(np.digitize(d_raw, edges) - 1, 0, len(edges) - 2)
    med = np.array([np.median(y_raw[bin_idx == k]) for k in range(len(edges) - 1)])
    resid = y_raw - med[bin_idx]
    sigma = 1.4826 * np.median(np.abs(resid - np.median(resid)))
    removed = resid < -3.0 * sigma  # data-driven QC: independent of `injected`
    keep = ~removed
    mid = (edges[:-1] + edges[1:]) / 2
    mean = np.array([y_raw[keep & (bin_idx == k)].mean() for k in range(len(edges) - 1)])
    a, Lf, r2 = fit_decay(mid, mean)
    reach = float(reach_from_params(a, Lf, threshold))
    return {"area": area, "raw_d": d_raw, "raw_y": y_raw, "removed": removed, "rem_pct": 100.0 * removed.mean(),
            "d": mid, "y": mean, "a": a, "L": Lf, "r2": r2, "reach": reach}


def simulate(threshold=None, equal_exponents=False):
    """Simulate two full traverses (parks A and B) and twelve parks with edge cooling dT and decay length L.
    Every park's reach R is derived uniformly from (dT, L, threshold), and parks A/B stay identical across pages."""
    thr = THRESHOLD if threshold is None else threshold
    rng = np.random.default_rng(7)
    area = np.array([2, 3, 5, 7, 10, 14, 18, 25, 32, 40, 50, 60], float)
    dT = 1.2 * (area / 5) ** 0.37 * np.exp(rng.normal(0, 0.08, area.size))
    ia, ib = list(area).index(5), list(area).index(40)
    if equal_exponents:
        R_target = 110 * (area / 5) ** 0.37 * np.exp(rng.normal(0, 0.08, area.size))
        L = R_target / np.log(np.maximum(dT / thr, 1.05))
        # Simulate A and B traverses using the equal-exponent target parameters, then write the fitted values back
        prof = {
            "A": _simulate_traverse(np.random.default_rng(3), 5, float(dT[ia]), float(L[ia]), thr),
            "B": _simulate_traverse(np.random.default_rng(5), 40, float(dT[ib]), float(L[ib]), thr),
        }
    else:
        L = 80 * (area / 5) ** 0.33 * np.exp(rng.normal(0, 0.09, area.size))
        prof = {
            "A": _simulate_traverse(np.random.default_rng(3), 5, 1.2, 80, thr),
            "B": _simulate_traverse(np.random.default_rng(5), 40, 2.6, 160, thr),
        }
    dT[ia], L[ia] = prof["A"]["a"], prof["A"]["L"]
    dT[ib], L[ib] = prof["B"]["a"], prof["B"]["L"]
    R = reach_from_params(dT, L, thr)
    xy = np.array([[2.2, 6.3], [9.8, 1.6], [3.1, 2.2], [8.9, 6.6], [5.3, 6.9], [10.6, 4.4],
                   [1.6, 4.3], [7.4, 1.6], [6.7, 5.2], [4.3, 4.3], [7.9, 3.6], [10.3, 6.3]])
    return prof, {"area": area, "dT": dT, "L": L, "R": R, "xy": xy, "A": ia, "B": ib, "threshold": thr}


def stats(prof, parks):
    """Every number quoted on the slides, from the simulated data: unrounded ratios, paired bootstrap CIs,
    and explicit guards for extreme thresholds or degenerate resamples."""
    valid = parks["R"] > 0
    n_total = int(parks["area"].size)
    n_valid = int(valid.sum())
    n_excl = n_total - n_valid
    x, R, dT = parks["area"][valid], parks["R"][valid], parks["dT"][valid]

    b = c = pb = pc = blo = bhi = clo = chi = dbc = dlo = dhi = 0.0
    n_boot = 0
    regime = "insuff"
    if n_valid >= 4:
        b, _ = fit_power(x, R)
        c, _ = fit_power(x, dT)
        pb, pc = (2 ** b - 1) * 100, (2 ** c - 1) * 100
        dbc = b - c
        rng = np.random.default_rng(11)
        boot = []
        for _ in range(2000):  # resample valid parks, refit both exponents on the same resample
            k = rng.integers(0, x.size, x.size)
            if np.unique(x[k]).size >= 3:
                boot.append((fit_power(x[k], R[k])[0], fit_power(x[k], dT[k])[0]))
        n_boot = len(boot)
        if n_boot >= 500:
            arr = np.array(boot)
            q = lambda v: np.percentile(v, [2.5, 97.5])  # noqa: E731
            (blo, bhi), (clo, chi), (dlo, dhi) = q(arr[:, 0]), q(arr[:, 1]), q(arr[:, 0] - arr[:, 1])
            if np.all(np.isfinite([b, c, blo, bhi, clo, chi, dlo, dhi])) and (dhi - dlo) > 1e-6:
                regime = "pos" if dlo > 0 else ("neg" if dhi < 0 else "zero")

    RA_raw, RB_raw = float(prof["A"]["reach"]), float(prof["B"]["reach"])
    RA, RB = int(round(RA_raw)), int(round(RB_raw))
    if RA_raw >= BIN_WIDTH and RB_raw >= BIN_WIDTH:
        ab_case, ratio = "both", RB_raw / RA_raw  # unrounded ratio
    elif 0 < RA_raw < BIN_WIDTH and RB_raw >= BIN_WIDTH:
        ab_case, ratio = "a_short", 0.0
    elif RA_raw <= 0 and RB_raw >= BIN_WIDTH:
        ab_case, ratio = "a_below", 0.0
    else:
        ab_case, ratio = "none", 0.0

    thr = float(parks["threshold"])
    thr_s = fmt_thr(thr)
    scope_zh = f"{n_valid} 个模拟公园" if n_excl == 0 else f"高于阈值的 {n_valid} 个模拟公园（另 {n_excl} 个低于阈值）"
    scope_en = f"{n_valid} simulated parks" if n_excl == 0 else f"{n_valid} of {n_total} parks above threshold"
    excl_zh = "" if n_excl == 0 else f"，已排除 {n_excl} 个低于阈值公园"
    excl_en = "" if n_excl == 0 else f"; {n_excl} below threshold excluded"

    st = {"b": b, "c": c, "pb": pb, "pc": pc, "blo": blo, "bhi": bhi, "clo": clo, "chi": chi,
          "dbc": dbc, "dlo": dlo, "dhi": dhi, "regime": regime, "n_valid": n_valid, "n_total": n_total,
          "n_excl": n_excl, "n_boot": n_boot, "dA": float(prof["A"]["a"]), "dB": float(prof["B"]["a"]),
          "remB": float(prof["B"]["rem_pct"]), "RA_raw": RA_raw, "RB_raw": RB_raw, "RA": RA, "RB": RB,
          "ratio": ratio, "ab_case": ab_case, "thr": thr, "thr_s": thr_s, "scope_zh": scope_zh,
          "scope_en": scope_en, "excl_zh": excl_zh, "excl_en": excl_en,
          "uhi": 4.1, "inB": float(1.25 * parks["dT"][parks["B"]])}
    # Pre-format shared A/B summary fragments for conclusion slide
    for lang in ("zh", "en"):
        st[f"ab_bullet_{lang}"] = TEXT[lang]["ab_bullet"][ab_case].format(**st)
        st[f"ab_note_{lang}"] = TEXT[lang]["ab_note"][ab_case].format(**st)
    return st


def verify_stats(st, prof, parks):
    """Upstream sanity check before building slides: all numeric stats finite, A/B synced across pages."""
    for k, v in st.items():
        if isinstance(v, (int, float)) and not np.isfinite(v):
            raise ValueError(f"Non-finite statistic {k}={v!r}")
    assert abs(prof["A"]["reach"] - parks["R"][parks["A"]]) < 1e-6, "Park A reach disagrees across pages"
    assert abs(prof["B"]["reach"] - parks["R"][parks["B"]]) < 1e-6, "Park B reach disagrees across pages"


# ---------------------------------------------------------------- figures, drawn at their size on the slide
def _frac(fig, ax, x, y):
    """Position of a data point as fractions of the saved image (x from the left, y from the top)."""
    fx, fy = fig.transFigure.inverted().transform(ax.transData.transform((x, y)))
    return fx, 1 - fy


def fig_map(path, t, st, parks, size=(9.2, 4.65)):
    """Surface temperature with the parks outlined. Fixed axes (no tight bbox) so park B's position can be returned
    as fractions of the image for the ring and the callout on the slide."""
    import matplotlib.pyplot as plt
    x, y = np.meshgrid(np.linspace(0, 12, 480), np.linspace(0, 8, 320))
    T = 30 + st["uhi"] * np.exp(-((x - 6.2) ** 2 / (2 * 3.2 ** 2) + (y - 4.1) ** 2 / (2 * 2.4 ** 2)))
    T += 0.25 * np.sin(1.7 * x) * np.cos(2.3 * y)
    for (px, py), A, dT, L in zip(parks["xy"], parks["area"], parks["dT"], parks["L"]):
        r = np.sqrt(A * 1e4 / np.pi) / 1000
        d = np.hypot(x - px, y - py) - r
        T -= np.where(d < 0, 1.25 * dT, dT * np.exp(-np.clip(d, 0, None) / (L / 1000)))
    fig = plt.figure(figsize=size)
    ax = fig.add_axes([0.1, 0.15, 0.74, 0.8])
    cax = fig.add_axes([0.86, 0.15, 0.025, 0.8])
    im = ax.imshow(T, extent=(0, 12, 0, 8), origin="lower", cmap="RdYlBu_r", vmin=27.5, vmax=34.5, aspect="auto")
    for (px, py), A in zip(parks["xy"], parks["area"]):
        ax.add_patch(plt.Circle((px, py), np.sqrt(A * 1e4 / np.pi) / 1000, fill=False, lw=1.5, color=INK))
    ax.set_xlabel(t["map"][0], fontsize=18)
    ax.set_ylabel(t["map"][1], fontsize=18)
    ax.tick_params(labelsize=18)
    cb = fig.colorbar(im, cax=cax)
    cb.set_label(t["map"][2], fontsize=18)
    cb.ax.tick_params(labelsize=18)
    fig.savefig(path, dpi=300)
    bx, by = parks["xy"][parks["B"]]
    rb = np.sqrt(parks["area"][parks["B"]] * 1e4 / np.pi) / 1000 + 0.25
    pts = {"B0": _frac(fig, ax, bx - rb, by + rb), "B1": _frac(fig, ax, bx + rb, by - rb),
           "label": _frac(fig, ax, 0.3, 7.75)}  # top left corner of the map: suburbs, no park
    plt.close(fig)
    return pts


def fig_sites(path, t, parks, size=(6.9, 5.0)):
    """Proposed study design: parks, four outward profiles each, weather stations; parks A and B named."""
    import matplotlib.pyplot as plt
    park_l, prof_l, stat_l = t["sites"]
    fig, ax = plt.subplots(figsize=size)
    ax.set_facecolor("#F3F4F2")
    for k, ((px, py), A) in enumerate(zip(parks["xy"], parks["area"])):
        r = np.sqrt(A * 1e4 / np.pi) / 1000
        ax.add_patch(plt.Circle((px, py), r, color="#9CC5A9", ec=GREEN, lw=1.2, label=park_l if k == 0 else None))
        for dx, dy in ((1, 0), (-1, 0), (0, 1), (0, -1)):
            ax.plot([px + dx * r, px + dx * (r + 0.8)], [py + dy * r, py + dy * (r + 0.8)], color=ORANGE, lw=1.6,
                    label=prof_l if k == 0 and dx == 1 else None)
        if k in (parks["A"], parks["B"]):
            ax.text(px + r + 0.12, py + r + 0.12, "A" if k == parks["A"] else "B", fontsize=19, fontweight="bold")
    ax.plot([3.6, 8.3, 9.5], [5.6, 4.9, 2.6], "^", ms=12, color=INK, label=stat_l)
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 8.6)
    ax.set_aspect("equal")
    ax.set_xlabel(t["map"][0], fontsize=18)
    ax.set_ylabel(t["map"][1], fontsize=18)
    ax.tick_params(labelsize=18)
    ax.legend(fontsize=17, frameon=False, ncol=3, loc="lower center", bbox_to_anchor=(0.5, 1.0), handletextpad=0.3,
              columnspacing=1.0)
    fig.savefig(path, dpi=300, bbox_inches="tight", pad_inches=0.05)
    plt.close(fig)


def fig_profiles(path, t, prof, thr, threshold=False, size=(12.2, 5.0)):
    """Cleaned 25 m bin means (dots) and the exponential decay fitted directly to them (lines) for parks A and B.
    Direct A/B labels sit inside 0-200 m so curves stay identifiable even when the far field is dimmed.
    With threshold=True: draws the threshold line, a 300 m reference line and crossing annotations."""
    import matplotlib.pyplot as plt
    from matplotlib.lines import Line2D
    xl, yl, name_l, legend_title, reach_l, ref300 = t["profile"]
    d = np.linspace(0, 800, 400)
    fig = plt.figure(figsize=size)
    ax = fig.add_axes([0.08, 0.17, 0.9, 0.78])
    handles, labels = [], []
    for name, col in (("A", GREY), ("B", GREEN)):
        p = prof[name]
        ax.plot(p["d"], p["y"], "o", ms=6, color=col, alpha=0.75)
        ax.plot(d, p["a"] * np.exp(-d / p["L"]), lw=3, color=col)
        handles.append(Line2D([], [], lw=3, marker="o", ms=6, color=col))
        labels.append(name_l.format(name=name, area=p["area"], r2=p["r2"]))
        if not threshold:  # direct curve tags inside 0-200 m so slide 10 is readable at a glance
            dx = 62 if name == "A" else 92
            dy = p["a"] * np.exp(-dx / p["L"]) + (0.14 if name == "B" else -0.22)
            ax.text(dx, dy, name, fontsize=20, fontweight="bold", color=col)
        if threshold and p["reach"] >= BIN_WIDTH:
            ax.plot([p["reach"]], [thr], "o", ms=12, mfc="white", mec=ORANGE, mew=2.5, zorder=5)
            xy = (p["reach"] + 55, max(1.6, thr + 0.9)) if name == "A" else (p["reach"] + 45, max(0.95, thr + 0.55))
            ax.annotate(reach_l.format(reach=int(round(p["reach"]))), (p["reach"], thr), xytext=xy,
                        fontsize=19, color=ORANGE, fontweight="bold",
                        arrowprops=dict(arrowstyle="-", lw=1.5, color=ORANGE))
    if threshold:
        ax.axhline(thr, color=ORANGE, lw=1.5, ls="--")
        ax.axvline(300, color="#8A939E", lw=1.2, ls=":")
        ymax = ax.get_ylim()[1]
        ax.text(306, ymax * 0.92, ref300, fontsize=16, color="#5F6B7A")
    ax.axhline(0, color="#BBBBBB", lw=1)
    ax.set_xlim(0, 800)
    ax.set_xlabel(xl, fontsize=18)
    ax.set_ylabel(yl, fontsize=18)
    ax.tick_params(labelsize=18)
    leg = ax.legend(handles, labels, title=legend_title, fontsize=18, title_fontsize=18, frameon=False,
                    loc="upper right")
    leg._legend_box.align = "left"  # works on Matplotlib 3.5+ (unlike legend(alignment="left"))
    fig.savefig(path, dpi=300)
    # Return far-field curve region box (x > 215 m, below the legend, above the x-axis) so add_dim leaves
    # y-axis, "200" tick and upper-right legend completely crisp and undimmed.
    y0_lim, y1_lim = ax.get_ylim()
    x215, y_dim_top = _frac(fig, ax, 215, min(y1_lim * 0.52, max(1.35, prof["B"]["a"] * np.exp(-215 / prof["B"]["L"]) + 0.45)))
    x800, y_dim_bot = _frac(fig, ax, 800, y0_lim + 0.02 * (y1_lim - y0_lim))
    pts = {"dim": (x215, y_dim_top, min(1.0, x800 + 0.01), y_dim_bot)}
    plt.close(fig)
    return pts


def fig_scaling(path, t, parks, key, ylabel, size=(5.9, 3.85)):
    """One quantity against park area on log axes, with the power-law fit when >= 4 parks are valid."""
    import matplotlib.pyplot as plt
    valid = parks["R"] > 0
    x, y = parks["area"][valid], parks[key][valid]
    fig, ax = plt.subplots(figsize=size)
    if x.size >= 4:
        p, k = fit_power(x, y)
        xs = np.geomspace(1.6, 75, 50)
        ax.plot(xs, k * xs ** p, lw=2.5, color=GREY)
    if x.size > 0:
        ax.plot(x, y, "o", ms=9, color=GREEN)
    for idx, name in ((parks["A"], "A"), (parks["B"], "B")):
        if parks["R"][idx] > 0:
            ax.plot(parks["area"][idx], parks[key][idx], "o", ms=15, mfc="none", mec=ORANGE, mew=2.5)
            ax.annotate(name, (parks["area"][idx], parks[key][idx]), xytext=(-26, 6), textcoords="offset points",
                        fontsize=19, fontweight="bold", color=ORANGE)
    ax.set_xscale("log")
    ax.set_yscale("log")
    ax.minorticks_off()
    ax.set_xticks([2, 5, 10, 20, 50])
    ax.set_xticklabels(["2", "5", "10", "20", "50"])
    yt = [50, 100, 200, 500] if key == "R" else [1, 1.5, 2, 3]
    ax.set_yticks(yt)
    ax.set_yticklabels([f"{v:g}" for v in yt])
    ax.set_xlabel(t["scale_labels"][0], fontsize=18)
    ax.set_ylabel(ylabel, fontsize=18)
    ax.tick_params(labelsize=18)
    fig.savefig(path, dpi=300, bbox_inches="tight", pad_inches=0.05)
    plt.close(fig)


def fig_traverse(path, t, prof, size=(10.5, 2.65)):
    """Park B's single traverse through the processing steps: kept readings, QC-flagged outliers, 25 m means, and the
    exact exponential decay fitted to those 25 m means (reused on slides 10-12). Sized to match on-slide width so
    axis and legend text stay >= 17 pt on the slide."""
    import matplotlib.pyplot as plt
    p = prof["B"]
    d_raw, y_raw, rem = p["raw_d"], p["raw_y"], p["removed"]
    d_line = np.linspace(0, 800, 400)
    raw, removed, means, fit, ylabel = t["traverse"]
    fig, ax = plt.subplots(figsize=size)
    ax.plot(d_raw[~rem], y_raw[~rem], ".", ms=4, color="#B8BEC6", label=raw)
    ax.plot(d_raw[rem], y_raw[rem], "x", ms=7, mew=2, color=ORANGE, label=removed)
    ax.plot(p["d"], p["y"], "o", ms=7, color=GREEN, label=means)
    ax.plot(d_line, p["a"] * np.exp(-d_line / p["L"]), lw=2.5, color=INK, label=fit)
    ax.set_xlim(0, 800)
    ax.set_xlabel(t["profile"][0], fontsize=19)
    ax.set_ylabel(ylabel, fontsize=19)
    ax.tick_params(labelsize=18)
    ax.legend(fontsize=19, frameon=False, ncol=4, loc="lower center", bbox_to_anchor=(0.5, 1.0),
              handletextpad=0.3, columnspacing=1.3)
    fig.savefig(path, dpi=300, bbox_inches="tight", pad_inches=0.05)
    plt.close(fig)


def fig_model(path, t, st, prof, size=(5.4, 4.6)):
    """What the two parameters mean: park B's fitted decay curve with edge cooling, decay length and reach."""
    import matplotlib.pyplot as plt
    p = prof["B"]
    dT, L, thr = p["a"], p["L"], st["thr"]
    xl, yl, reach_l, thr_l = t["model_fig"]
    thr_l = thr_l.format(**st)
    d = np.linspace(0, 800, 300)
    R = p["reach"]
    fig, ax = plt.subplots(figsize=size)
    ax.plot(d, dT * np.exp(-d / L), lw=3, color=GREEN)
    ax.axhline(thr, color=GREY, lw=1.5, ls="--")
    ax.text(790, thr + 0.1, thr_l, ha="right", fontsize=17, color="#5F6B7A")
    ax.annotate("", (0, dT), (0, 0), arrowprops=dict(arrowstyle="<->", lw=2, color=ORANGE))
    ax.text(35, dT * 0.9, r"$\Delta T_\mathrm{max}$", fontsize=20, color=ORANGE)
    ax.plot([L, L], [0, dT / np.e], ":", lw=2, color=INK)
    ax.text(L + 15, dT / np.e + 0.08, "$L$", fontsize=21)
    if R > 0:
        ax.plot([R], [thr], "o", ms=10, color=ORANGE)
        ax.annotate(reach_l, (R, thr), xytext=(R + 40, max(1.05, thr + 0.6)), fontsize=18, color=ORANGE,
                    arrowprops=dict(arrowstyle="-", lw=1.5, color=ORANGE))
    ax.set_xlim(0, 800)
    ax.set_ylim(0, max(dT, thr) * 1.08)
    ax.set_xlabel(xl, fontsize=18)
    ax.set_ylabel(yl, fontsize=18)
    ax.tick_params(labelsize=18)
    fig.savefig(path, dpi=300, bbox_inches="tight", pad_inches=0.05)
    plt.close(fig)


# ---------------------------------------------------------------- the deck
def main(out_dir, lang, equal_exponents=False):
    t = TEXT[lang]
    fig_dir = os.path.join(out_dir, "figures")
    os.makedirs(fig_dir, exist_ok=True)
    H.configure_matplotlib(t["font"])
    prof, parks = simulate(equal_exponents=equal_exponents)
    st = stats(prof, parks)
    verify_stats(st, prof, parks)
    f = lambda s: s.format(**st)  # noqa: E731  fill in the numbers computed from the data
    fp = lambda name: os.path.join(fig_dir, name + ".png")  # noqa: E731
    mp = fig_map(fp("fig01_map"), t, st, parks)
    fig_sites(fp("fig02_sites"), t, parks)
    fig_traverse(fp("fig03_traverse"), t, prof)
    fig_model(fp("fig04_model"), t, st, prof)
    pts = fig_profiles(fp("fig05_profiles"), t, prof, st["thr"])
    fig_profiles(fp("fig06_threshold"), t, prof, st["thr"], threshold=True)
    fig_scaling(fp("fig07_reach"), t, parks, "R", t["scale_labels"][1])
    fig_scaling(fp("fig08_edge"), t, parks, "dT", t["scale_labels"][2])
    eq = H.render_formula_png(r"$\Delta T(d)=\Delta T_\mathrm{max}\,e^{-d/L}$", fp("eq01"), fontsize=40)
    H.configure(fig_dir=fig_dir, lang=lang)  # accent="1C3D5A" etc. for another colour scheme

    prs = H.new_presentation()  # H.new_presentation("school_template.pptx") to build on a template
    H.title_slide(prs, t["title"], t["presenter"], t["affiliation"], date=t["date"], notes=t["title_notes"])
    H.outline_slide(prs, t["parts"], notes=t["outline_notes"])

    # 1 background. Short talk: no divider pages, the part number shows on the kicker chip.
    H.set_section(1)
    name = t["parts"][0]
    head, notes, points = t["bg"]
    s = H.content_slide(prs, name, f(head), t["cite"], f(notes))
    fig = H.add_picture_fit(s, "fig01_map", 0.5, H.TOP, H.W - 1.0, H.BOTTOM - H.TOP - 0.50, ha="c")
    (x0, y0), (x1, y1) = mp["B0"], mp["B1"]
    H.add_mark(s, fig, x0, y0, x1, y1, oval=True)
    cx, cy = H.fig_point(fig, *mp["label"])
    H.add_callout(s, cx, cy, 2.5, 0.55, [f(t["map"][3])])
    H.add_leader(s, cx + 1.2, cy + 0.55, *H.fig_point(fig, x0 + 0.02, y0 + 0.02))
    H.add_textbox(s, 0.5, fig[1] + fig[3] + 0.08, H.W - 1.0, 0.40, points, size=20, color=H.THEME["muted"], align="c",
                  spacing=1.0)
    head, notes, table, question, cites = t["gap"]
    s = H.content_slide(prs, name, head, cites, notes)
    H.add_three_line_table(s, table, 0.9, H.TOP + 0.3, 11.5, 2.9, col_widths=[4.4, 2.2, 1.9, 3.0])
    H.add_textbox(s, 0.9, 5.5, 11.5, 1.1, question, size=28, bold=True, color=H.THEME["accent"], align="c",
                  anchor="m")

    # 2 data and methods: proposed design, processing, model, illustrative model choice
    H.set_section(2)
    name = t["parts"][1]
    head, notes, table = t["site"]
    s = H.content_slide(prs, name, head, None, notes)
    H.add_picture_fit(s, "fig02_sites", 0.5, H.TOP, 6.9, H.BOTTOM - H.TOP, ha="l")
    H.add_three_line_table(s, table, 7.7, H.TOP + 0.8, 5.1, 2.6, col_widths=[2.0, 1.1, 2.0], size=18)
    head, notes, steps, details = t["flow"]
    s = H.content_slide(prs, name, head, None, f(notes))
    H.add_flow(s, steps, 0.6, H.TOP + 0.05, H.W - 1.2, box_h=0.75,
               details=[[f(ln) for ln in col] for col in details])
    H.add_picture_fit(s, "fig03_traverse", 0.6, 3.92, H.W - 1.2, H.BOTTOM - 3.92, ha="c")
    head, notes = t["method"]
    s = H.content_slide(prs, name, head, None, f(notes))
    H.add_stepbar(s, steps, 2)
    H.add_formula(s, eq, 0.5, H.TOP + 0.15, w=6.6)
    for k, (term, text) in enumerate(t["terms"]):
        runs = [[(f(seg), style) for seg, style in para] for para in text]
        H.add_term(s, 0.5, 3.3 + 1.1 * k, 6.6, term, runs, head_w=2.2, h=0.85)
    H.add_picture_fit(s, "fig04_model", 7.4, H.TOP + 0.1, H.W - 7.9, H.BOTTOM - H.TOP - 0.1, ha="r")
    head, notes, table, note_line = t["table_head"]
    s = H.content_slide(prs, name, head, None, notes)
    H.add_stepbar(s, steps, 3)
    H.add_three_line_table(s, table, 0.9, H.TOP + 0.55, 11.5, 3.2, col_widths=[3.6, 2.4, 3.3, 2.2],
                           highlight_rows=[2], bold_cells=[(3, 1), (3, 2)])
    H.add_textbox(s, 0.9, H.TOP + 4.05, 11.5, 0.55, note_line, size=20, color=H.THEME["muted"], align="c", anchor="m")

    # 3 results: question, two parks (near edge with far field dimmed, then threshold + 300 m), scaling
    H.set_section(3)
    name = t["parts"][2]
    H.question_slide(prs, t["question"][0], kicker=name, notes=t["question"][1])
    head, notes = t["near"]
    s = H.content_slide(prs, name, f(head), t["cite"], f(notes))
    fig = H.add_picture_fit(s, "fig05_profiles", 0.5, H.TOP, H.W - 1.0, H.BOTTOM - H.TOP, ha="c")
    H.add_dim(s, fig, *pts["dim"])  # dims only the far-field curves; y-axis, "200" tick and legend stay crisp
    head, notes = t["far"][st["ab_case"]]
    s = H.content_slide(prs, name, f(head), t["cite"], f(notes))
    H.add_picture_fit(s, "fig06_threshold", 0.5, H.TOP, H.W - 1.0, H.BOTTOM - H.TOP, ha="c")

    reg = st["regime"]
    head, notes = t["scale"][reg]
    s = H.content_slide(prs, name, f(head), t["cite"], f(notes))
    caps = None if reg == "insuff" else [[(f(a), {}), (f(b), {"sup": True}), (f(c), {})] for a, b, c in t["scale_caps"]]
    H.add_figure_row(s, ["fig07_reach", "fig08_edge"], 0.5, H.TOP, H.W - 1.0, H.BOTTOM - H.TOP - 0.52, captions=caps)
    summary_line = f(t["scale_insuff"]) if reg == "insuff" else f(t["scale_diff"])
    H.add_textbox(s, 0.5, H.BOTTOM - 0.45, H.W - 1.0, 0.42, summary_line, size=20, bold=True,
                  color=H.THEME["accent"], align="c", anchor="m", spacing=1.0)

    head, points, notes = t["concl"][reg]
    H.conclusion_slide(prs, [f(p) for p in points], kicker=f"4. {t['parts'][-1]}", headline=f(head), notes=f(notes))
    H.ref_slide(prs, t["refs"])
    print(H.save(prs, os.path.join(out_dir, "talk.pptx")))


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("out_dir", nargs="?", default="example_talk")
    ap.add_argument("--lang", choices=["zh", "en"], default="zh")
    a = ap.parse_args()
    main(a.out_dir, a.lang)
