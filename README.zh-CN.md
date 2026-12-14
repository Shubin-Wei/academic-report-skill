# academic-ppt

[English](README.md) | 简体中文

帮你做学术汇报 PPT 的 agent 技能：组会、学术会议报告、课程汇报、开题与答辩，中文和英文汇报都能做。遵循 [Agent Skills](https://agentskills.io) 开放格式，Claude Code、Codex、Antigravity（agy）、Gemini CLI、Cursor、GitHub Copilot、OpenCode 等 agent 都能用。

![academic-ppt 示例页面预览](assets/preview-zh.png)

*示例页面节选自 `examples/example_build.py`（模拟数据）：流程图配质控剖面、STIX 公式配参数示意、大图直标配 300 m 参考线、并列对照图配配对重采样置信区间。*

它做的不只是“生成幻灯片”，而是一套完整的流程：

- **全场一句话，每页一个判断**：大纲先写听众要带走的一句话和它回答的问题；问题单独一页亮出，结论页逐条回答、讲意义或下一步，并把关键结果图留在屏上供提问时指认。
- **标题有节奏、屏上书面化**：定位、测线、方法与原始对比页用精炼学术短语，关键发现与收束页再落一句书面论断，避免每页顶部公式化硬挂结论；屏上严禁“这条/这个/……了吗/研究人员……”等口语化与讲稿腔表述。
- **先定结构，再改格式**：选题、大纲、初稿三处与你确认，已确认且未改动的结构不再追问；组会走轻量流程，答辩开题走完整流程。
- **有研究者的判断**：开工前先问你最想让听众记住什么、最意外的发现、最可能被挑刺的点；讲稿讲出取舍和意外，不只罗列结论。
- **论文图读法**：先明确要比较哪两处。长条带可配同倍率局部，跨期剖面先核对坐标与时间，观察和解释可分步展示。见[读图与试排](skills/academic-ppt/references/paper-figures.md)。
- **图是证据**：文献图从原文 300 dpi 截取，图上加醒目且准确的框、圈、引线和中文标签；不用 AI 生成的图。
- **逐句有出处、引用规范**：屏上文字和讲稿逐句对应原文摘句（`出处核对.md`），措辞不比原文更绝对；页脚按作者—年份引用，改过的图注明“据……修改”，参考文献表按 GB/T 7714—2015 或 APA 7 写，审计脚本核对屏上引用和参考文献表一一对应。
- **不露馅**：屏上和讲稿里没有一眼看出不是讲者自己写的文字：对话残留（“根据您提供的资料”“以下是修改后的”）、未填的占位（“××大学”“[此处插入图]”）、讲稿里的时长括号和制作标签、把讲者自己的工作说成“该研究”；讲稿里的文献、术语和经历都是讲者答得上来的。
- **讲稿排练，提示词上台**：备注里写完整讲稿，用来排练、估时和核对出处；另导出每页“到点时间、标题、开口第一句”的提示词，上台看提示词讲。
- **不像 AI 模板**：版式从内容长出来；不用大数字贴片、细竖条加框、图标和 emoji、渐变发光、氛围配图、伪图表，不在每页或连续多页的相同位置反复塞入同类型的提示条、标签块或同构要点栏，不写“四字标签：一句整话”的对称排比和“赋能、闭环”式空话；全篇疏密有节奏，每页一个焦点。
- **科研版式积木**：带直接短标题的并列对照图（不套用论文 `(a)(b)` 编号）、每步注明数据和参数的流程图、聚光灯与局部压淡页、核心问题页、长汇报用的章节过渡页、可高亮重点行的三线表、STIX 类 LaTeX 字体公式。紧凑主色眉标顶栏配纯白证据区（也可选无顶栏版式；套用学校模板时自动关闭顶栏避免冲突）。
- **中英文汇报**：`configure(lang="en")` 切换英文字体和默认文字，讲稿按英文词数估算时长，审计按英文标准检查。
- **自动自检**：审计脚本检查字号、字数、越界、重叠、溢出、拉伸、讲稿缺失、标题论断、引用格式、与标题抢焦点的粗体大字、AI 味和露馅；渲染脚本出总览图和逐页大图，并检查回退字体。

## 安装

### 用 skills 命令（推荐）

[skills](https://github.com/vercel-labs/skills) 命令会检测你装了哪些 agent，并把技能装到各自的目录里。需要 Node.js。

```bash
npx skills add Shubin-Wei/academic-ppt-skill -g     # 装到用户目录，所有项目都能用
npx skills add Shubin-Wei/academic-ppt-skill        # 只装进当前项目
```

只装给某几个 agent 时用 `-a`，例如 `-a codex -a antigravity`。常用的 agent 名：`claude-code`、`codex`、`antigravity`、`gemini-cli`、`cursor`、`github-copilot`、`opencode`。以后更新用 `npx skills update`，卸载用 `npx skills remove academic-ppt`。

### 用 agent 自带的安装方式

- **Claude Code**：在 Claude Code 里依次运行

  ```
  /plugin marketplace add Shubin-Wei/academic-ppt-skill
  /plugin install academic-ppt@academic-ppt
  ```

- **Codex**：在 Codex 里输入

  ```
  $skill-installer install https://github.com/Shubin-Wei/academic-ppt-skill/tree/main/skills/academic-ppt
  ```

### 手动安装

下载本仓库，把 `skills/academic-ppt/` 整个文件夹复制到对应目录：

| agent | 所有项目都能用 | 只在当前项目用 |
|---|---|---|
| Claude Code | `~/.claude/skills/` | `.claude/skills/` |
| Codex | `~/.agents/skills/` | `.agents/skills/` |
| Antigravity | `~/.gemini/config/skills/` | `.agents/skills/` |
| Gemini CLI | `~/.gemini/skills/` | `.agents/skills/` |
| Cursor | `~/.cursor/skills/` | `.agents/skills/` |
| GitHub Copilot | `~/.copilot/skills/` | `.agents/skills/` |
| OpenCode | `~/.config/opencode/skills/` | `.agents/skills/` |

装好后新开一个会话，技能才会被加载。

### 运行环境

技能里的脚本需要 Python 3.9+：

```bash
pip install python-pptx Pillow PyMuPDF matplotlib numpy
```

渲染检查还需要 LibreOffice 和 poppler-utils（`pdftoppm`、`pdffonts`、`pdftotext`）；在 Windows 上也可以用 PowerPoint + pywin32。电脑上要装有微软雅黑（或改用思源黑体），否则渲染出来的换行和 PowerPoint 不一致。有些 agent 的沙箱禁止 Unix socket，LibreOffice 会启动失败，这时在普通终端里运行渲染命令即可。

## 使用

在 agent 里直接说要做什么，agent 会按技能的描述自动调用它：

- “帮我做一个 15 分钟的组会汇报 PPT，讲我这篇论文的结果”
- “做一个课程汇报，主题是……，要回答两个问题：……”
- “检查并美化这个 PPT：talk.pptx”

也可以点名调用：Claude Code 输入 `/academic-ppt`，Codex 输入 `$academic-ppt`。

技能遇到不确定信息会先向你确认（场合、时长、汇报人信息、内容范围、模板与输出文件名等），在对话中确认大纲后，**默认只输出最终 `.pptx` 文件**（完整讲稿已内置在每页备注里；截图、构建脚本和渲染预览都放在系统临时目录并在交付前清理）。只有你明确要求时，才会额外导出 `讲稿.md`、`提示词.md`、`出处核对.md` 等附带文档。

脚本也可以单独用：

```bash
S=skills/academic-ppt/scripts
python $S/audit_deck.py talk.pptx              # 审计
python $S/render_preview.py talk.pptx           # 总览拼图；--full 出逐页大图
python $S/export_notes.py talk.pptx --check     # 仅统计字数与估时，不生成任何额外文件
python $S/export_notes.py talk.pptx --cues      # 按需导出讲稿和提示词、估算时长；--stamp 写入到点时间
python $S/pdf_tools.py pages paper.pdf 3 6      # 翻看文献的图
python $S/pdf_tools.py crop paper.pdf 5 0.08 0.10 0.92 0.55 fig.png
python examples/example_build.py demo           # 生成一场完整的示例汇报（模拟数据）；加 --lang en 生成英文示例
python $S/inspect_template.py school.pptx       # 查看学校模板的版式和装饰位置
```

## 目录

```
skills/academic-ppt/
  SKILL.md                    流程、确认点、红线
  agents/openai.yaml          Codex 的显示名和默认提示
  references/
    design-and-figures.md     页面骨架、标题论断、字号配色、版式库、禁用样式、选图与标注、学科证据页
    paper-figures.md          论文多分图、同倍率局部、剖面对比及复核
    script-and-citations.md   讲稿写法、时长、答疑准备、页脚引用与参考文献表
    templates.md              大纲、出处核对、说明、答疑、确认点清单、盲审/科研复核提示词与文献检索模板
  scripts/
    ppt_helpers.py            python-pptx 函数库
    talk_skeleton.py          生成脚本的起点
    recipes.py                各版式积木的简洁写法速查
    inspect_template.py       查看学校模板的版式、装饰与残留提示字
    audit_deck.py             审计
    render_preview.py         渲染与字体检查
    export_notes.py           讲稿与提示词导出、时长（--stamp 另存排练稿）
    pdf_tools.py              文献翻页与截图
examples/
  example_build.py            完整示例汇报（模拟数据，独立展示与回归测试用）
.claude-plugin/               Claude Code 插件清单
```

## 自定义

- 配色和字体：`ppt_helpers.configure(accent="1C3D5A", accent2="C55A11", latin="Arial")`。
- 学校或单位模板：`ppt_helpers.new_presentation("template.pptx")` 会保留模板的母版、删掉其中的示例页。
- 审计阈值：见 `audit_deck.py` 开头的检查项说明；允许的字体用 `--fonts` 指定。

## 参考

版式依据：Alley, M., Neeley, K.A., 2005. Rethinking the design of presentation slides: a case for sentence headlines and visual evidence. Technical Communication 52(4), 417–426；Alley, M., Schreiber, M., Ramsdell, K., Muffo, J., 2006. How the design of headlines in presentation slides affects audience retention. Technical Communication 53(2), 225–234；Garner, J.K., Alley, M., 2013. How the design of presentation slides affects audience comprehension: a case for the assertion–evidence approach. International Journal of Engineering Education 29(6), 1564–1579；Naegle, K.M., 2021. Ten simple rules for effective presentation slides. PLoS Computational Biology 17(12), e1009554。

设计时参考了这些开源技能的做法，并按中文学术汇报的实际修改经验取舍：
[anthropics/skills（pptx）](https://github.com/anthropics/skills)、
[Gabberflast/academic-pptx-skill](https://github.com/Gabberflast/academic-pptx-skill)、
[ForgerWise/academic-paper-slides](https://github.com/ForgerWise/academic-paper-slides)、
[pic-wang/academic-pptx-skill](https://github.com/pic-wang/academic-pptx-skill)、
[PHY041/claude-skill-academic-ppt](https://github.com/PHY041/claude-skill-academic-ppt)。

## 许可证

MIT，见 [LICENSE](LICENSE)。
