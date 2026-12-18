# academic-skills

[![License: MIT](https://img.shields.io/badge/License-MIT-24292f.svg?style=flat-square)](LICENSE)
[![Agent Skills](https://img.shields.io/badge/Standard-Agent_Skills-24292f.svg?style=flat-square)](https://agentskills.io/)
[![Agent Plugins](https://img.shields.io/badge/Standard-Agent_Plugins-24292f.svg?style=flat-square)](https://agent-plugins.org/)
[![skills.sh](https://skills.sh/b/Shubin-Wei/academic-skills)](https://skills.sh/Shubin-Wei/academic-skills)
[![CI](https://github.com/Shubin-Wei/academic-skills/actions/workflows/ci.yml/badge.svg)](https://github.com/Shubin-Wei/academic-skills/actions/workflows/ci.yml)

[English](README.md) | 简体中文

agent 本来就能写报告、做幻灯片。这两个技能让它交出经得起老师、答辩委员和审稿人检查的成品：照你的学校或期刊规范，出处能核实，图承担证据，读起来像你自己写的。

一个仓库里的两个学术 agent 技能，中文英文都能用：**academic-report** 写和检查课程报告、学位论文、期刊稿件，交 Word 或 LaTeX；**academic-ppt** 做学术汇报 PPT，讲稿写在每页备注里。两者都采用开放的 [Agent Skills](https://agentskills.io) 与 [Agent Plugins](https://agent-plugins.org/) 标准（常驻 frontmatter 合计约 520 tokens），Claude Code、Codex、Antigravity、Gemini CLI、Cursor、GitHub Copilot、OpenCode 等读取 `SKILL.md` 的 agent 都能用。

| 技能 | 用于 | 交付 |
|---|---|---|
| [academic-report](#academic-report) | 课程报告、文献综述、实验报告、作业、开题报告、读书与实习报告、学位论文、期刊稿件 | `.docx`，或 LaTeX 源文件与 `.pdf` |
| [academic-ppt](#academic-ppt) | 组会、学术会议与课程汇报、文献汇报、开题与答辩 | `.pptx`，完整讲稿在备注里 |

## 快速安装

```bash
# 通用安装（自动识别 Claude Code、Codex、Antigravity、Cursor、Gemini CLI 等）
npx skills add Shubin-Wei/academic-skills -g

# 只装一个技能 / 只装到当前项目
npx skills add Shubin-Wei/academic-skills -g --skill academic-ppt
npx skills add Shubin-Wei/academic-skills

# 或用 GitHub CLI（v2.90+）
gh skill install Shubin-Wei/academic-skills
```

<details>
<summary><strong>各 agent 原生插件与手动安装（Claude Code、Codex、Antigravity、Gemini CLI、Cursor、Claude 网页版）</strong></summary>

- **Claude Code**：
  ```
  /plugin marketplace add Shubin-Wei/academic-skills
  /plugin install academic-report@academic-skills
  /plugin install academic-ppt@academic-skills
  ```
  Claude Code 2.1.275+ 也可一步安装：`/plugin install academic-ppt --marketplace Shubin-Wei/academic-skills`。
- **OpenAI Codex CLI**（通过 `.codex-plugin/plugin.json` 与 `.agents/plugins/marketplace.json` 原生安装）：
  ```bash
  codex plugin marketplace add Shubin-Wei/academic-skills
  codex plugin add academic-skills@academic-skills
  ```
  或单个安装：`$skill-installer install https://github.com/Shubin-Wei/academic-skills/tree/main/skills/academic-report`。
- **Antigravity CLI**：
  ```bash
  agy plugin install https://github.com/Shubin-Wei/academic-skills.git
  ```
- **Gemini CLI**：
  ```bash
  gemini skills install https://github.com/Shubin-Wei/academic-skills.git --path skills
  ```
- **Cursor / Agent Plugins 客户端**（基于根目录 `plugin.json`）：软链接或克隆到 `~/.cursor/plugins/local/academic-skills`，或运行 `npx skills add Shubin-Wei/academic-skills -a cursor`。
- **Claude 网页版和桌面版**：把单个技能文件夹压缩成 zip（压缩包顶层就是该文件夹），在设置里作为技能上传。提问、结构和写作规则照常起作用；渲染检查需要 LibreOffice（LaTeX 还需 TeX）。
- **手动复制** — 把 `skills/academic-report/`、`skills/academic-ppt/` 或两者复制到：

  | agent | 所有项目都能用 | 只在当前项目用 |
  |---|---|---|
  | Claude Code | `~/.claude/skills/` | `.claude/skills/` |
  | Codex | `~/.agents/skills/` | `.agents/skills/` |
  | Antigravity | `~/.gemini/config/skills/` | `.agents/skills/` |
  | Gemini CLI | `~/.gemini/skills/` | `.agents/skills/` |
  | Cursor | `~/.cursor/skills/` | `.agents/skills/` |
  | GitHub Copilot | `~/.copilot/skills/` | `.agents/skills/` |
  | OpenCode | `~/.config/opencode/skills/` | `.agents/skills/` |

装好后新开一个会话即可加载。随时运行 `python3 skills/academic-report/scripts/doctor.py` 或 `python3 skills/academic-ppt/scripts/doctor.py` 一键检查 Python 依赖、渲染工具与字体。

</details>

### 一次完整对话长什么样

```text
你：   帮我用 Word 写一份 3000 字的城市公园降温效应课程报告，文献在 papers/ 里。
Agent：动笔前先确认 3 件事（括号内为推荐）：
       1. 写作规范：(a) 按你提供的学校规范/范例（推荐） (b) 按技能默认 GB/T 7714
       2. 前置部分：封面 + 中文摘要 + 参考文献（推荐），还是另加目录/英文摘要？
       3. 引用格式：著者—出版年制（推荐）还是上标顺序编码制？
       [停下等待回答——此时不建目录、不写文件]
你：   按 school_rules.pdf，默认前置部分，著者—出版年制；把不变的设置存下来。
Agent：[读规范与文献 → 保存 .agents/academic-profile.md → 给出按问题组织的大纲请你确认]
你：   大纲可以，开始写。
Agent：[在临时 $WORKDIR 写作与构图 → 生成 report.docx → audit_report.py 修到 0 FAIL
        → check_pdf.py 逐页检查 → Crossref 核实题录 → 换一双眼睛复核
        → 目录里只交付 report.docx，对话里附简明交稿摘要]
```

## 先试一次

[安装到当前项目](#快速安装)后，可以直接用仓库里的样例试两种只读任务。

- `$academic-report 只检查 evals/academic-report/fixtures/flawed_report.md，指出最影响可信度的三处问题，附原句，不改文件。`
- `$academic-ppt 这场汇报共 10 分钟，含 2 分钟问答。按每分钟 150 字检查 evals/academic-ppt/fixtures/talk.pptx，至少要精简多少字？只估时。`

也可以在仓库根目录直接运行下面的离线检查。第一条只用 Python 标准库，第二条需要 `python-pptx`。

```bash
python3 skills/academic-report/scripts/verify_refs.py examples/academic-report/latex/refs.bib --preview
python3 skills/academic-ppt/scripts/export_notes.py evals/academic-ppt/fixtures/talk.pptx --check --minutes 8
```

第一条列出 6 条题录，不向 Crossref 发送请求。第二条排除备用页后统计到 1,352 字，约 9 分 01 秒。要在 8 分钟内讲完，至少精简 152 字，另给停顿留时间。

新写整篇默认先确认要求。可以指定“只给大纲”“只改第 3 页”或“按默认直接出初稿，不用等确认”。缺少的事实不会凭空补齐。

## academic-report

学术书面报告的 agent 技能：课程报告、文献综述、实验报告、作业、课程设计与项目报告、开题报告、读书报告、实习报告、本科与硕士学位论文、期刊投稿稿件，中文或英文。

![academic-report 生成的示例报告](assets/academic-report/preview.png)

*同一份示例报告（模拟数据）分别生成的 Word 版（上，`build_docx.py`）和 LaTeX 版（下，`assets/latex/zh`）：封面、带编号公式的方法章、图与图注和三线表的结果章、GB/T 7714 参考文献表。*

### 用了技能之后有什么不同

- **先问再写**：第一次回复只问几个问题（Word 还是 LaTeX、按谁的规范、要哪些前置部分、什么引用格式），每题带推荐答案，然后停下等你回答。你同意的话，它把不变的设置（学校、规范、引用格式、你提过的修改意见）存进 `.agents/academic-profile.md`，和 academic-ppt 共用，下次只问新的。
- **先定结构再改格式**：大纲从报告要回答的问题写起，你确认之后才写正文。
- **每条事实都能追到出处**：借来的每句话对应原文摘句，参考文献表逐条对 Crossref 核实。
- **读起来像作者自己写的**：空话、对称凑数、助手腔和对话残留改写成本文的具体对象和证据；事实、限定词和真实的步骤词保留。
- **交稿前自己检查**：审计脚本查语言、引用和图表位置，渲染检查逐页看 PDF；`evals/` 用真实的 agent 运行检验技能本身。

| 改写前 | 改写后 |
|---|---|
| 城市公园的降温效应具有重要意义。夏季午后，大型公园周边约 300 m 内的街区气温比远处低。 | 大型公园周边约 300 m 内的街区，夏季午后气温低于远处街区。 |
| 此外，值得注意的是，小型公园在一定程度上也可能具有一定的降温作用。 | 小型公园也可能有降温作用。 |

<details>
<summary><strong>完整功能</strong></summary>

- **先问再写**：第一次回复只提问，问完停下等你回答，回答前不写大纲和正文、不生成文件：LaTeX 还是 Word；按哪份学校规范、期刊指南或范例；要不要封面、扉页、声明、中英文摘要、目录、致谢、附录；引用用 GB/T 7714—2015 著者—出版年制还是顺序编码制、GB/T 7714—2025、APA 7 或期刊格式；还有哪些语言要求。期刊稿件先问目标期刊、投稿要求和格式模板，格式以期刊为准。答案写成一页“规范摘录”，排版和自检都照它执行。
- **只交成品**：默认只向你的目录输出 Word 的 `.docx`，或 LaTeX 的源文件与 `.pdf`（要 PDF 时 Word 版也给）；规范摘录、大纲、出处核对、脚本、预览图都放在系统临时目录，在对话中给你确认，你要时才导出。
- **先定结构再改格式**：大纲从报告要回答的问题写起，章节按问题组织，不按文献、案例或时间罗列；大纲和初稿都先确认结构，再磨格式。
- **学术语言**：书面语，不绝对化，不防御式写作，测量、推断和模拟分开说；正文以文字讲规律，数字少而关键，成组数值进表格；中文用全角弯引号（Word 里引号设中文字体，不显示成英文引号），英文用英文引号；避免 AI 味的四个典型特征：空洞无物的安全词汇、对称递进的结构、过度顺滑的行文、助手腔；不贴标签：术语的英文或缩写只注一次，不自造短词加引号，不用短横线拼词；不露馅：没有对话残留（“根据您提供的资料”“以下是修改后的”）、未填的占位（“××大学”“[此处插入图]”）、把作者自己的工作写成“所给数据”的句子，文献和经历不超出作者的身份和实际。
- **出处可查**：借来的每条事实都对应原文摘句；正文引用与文献表一一对应；顺序编码制的序号一律排成上标；题录逐条对 Crossref 核实；转引注明。
- **图要有论证作用**：图表只在比文字更清楚的地方用，不为“图文表并茂”凑数；原理图用文献经典原图 300 dpi 截取并在图题注出处（改动过写“据……修改”），结果图用真实数据按本领域期刊常见画法绘制；agent 不自己画流程图、技术路线图和示意图，这类图用文献原图或由你提供，没有就改成表格；三线表、编号公式；图只放在段落之间；表格跨页时续页省略表题、重复表头、右上方写“续表××”，分块的大表在接口处注明“接下页”“接上页”。
- **Word 不用手调格式**：`report.md` + `report.toml` → `.docx`，含封面、罗马与阿拉伯分节页码、“左题目右章名”页眉、Word 原生公式、三线表（跨页自动拆开写“续表”，大表可分块）、脚注（1 2 或 ① ②）、交叉引用、目录域、“1.1”或“一、（一）”两套标题编号、顶格的关键词行，扉页与原创性声明，各级标题字体、缩进和段前段后可配，支持学校 `.dotx` 模板，以及期刊稿件模式（双倍行距、连续行号、图题集中在文末）。
- **LaTeX 模板**：用户有学校、课程或期刊模板就用用户的（附常见期刊类的投稿版选项）；没有时用共用 `reportstyle.sty` 的两个入口——`main.tex`（ctexbook，分章的报告和学位论文）和 `article.tex`（ctexart，不分章的短报告、实验报告、作业，含首页表头信息和题解环境），gbt7714 引用，也能读 biblatex。
- **各文体骨架**：课程报告与综述、学位论文、实验报告、作业、课程设计、开题报告、读书报告、实习报告、期刊稿件各有一套章节骨架。
- **自检**：审计语体、AI 味四类特征、标签（重复的英文注释、无出处的引号短词、短横线拼词）、露馅（对话残留、占位符、emoji、Word 和 LaTeX 里残留的 Markdown 符号）、中文引号（直引号、不成对、Word 里设成西文字体）、数字堆砌、标题标点、引用（含未上标的序号）、自己画的流程图（TikZ、Mermaid、Word 形状和 SmartArt）、图表提及（每张图表都在首次提及之后）、文献条目末尾的点号，汇总摘要字数和关键词数（读 `.md`、`.docx`、`.tex`）；检查渲染后的 PDF（图表先于引用出现、章节末尾以外超过 3 cm 的空白并指出放不下的图、单图占页、图插在段落中间、图与图题分页、图表离首次提及太远、跨页表格缺“续表”、关键词缩进或与摘要分页、回退字体）并出缩略图。

</details>

### 依赖

```bash
pip install python-docx pymupdf matplotlib numpy pillow pypandoc_binary   # Python 3.11+
```

- Word 公式由 pandoc 转换（`pypandoc_binary` 自带 pandoc）。
- 渲染 `.docx` 需要 LibreOffice；目录通过 LibreOffice 自带的 Python（UNO）刷新。
- LaTeX 需要 TeX Live 或 TinyTeX（XeLaTeX、ctex、gbt7714、latexmk）。装有宋体、黑体和 Times New Roman 时使用，否则回退到 Fandol 和 TeX Gyre Termes。
- `verify_refs.py` 需要能访问 Crossref。

### 使用

直接告诉 agent 要做什么：

- “用 Word 写一份关于……的课程报告，这是课程要求和文献”
- “把这些结果写成学位论文的一章，用 LaTeX”
- “检查 report.docx 的引用和排版”

也可以点名调用：Claude Code 里 `/academic-report`，Codex 里 `$academic-report`。

脚本可以单独用：

```bash
S=skills/academic-report/scripts
python3 $S/doctor.py                               # 一键诊断 Python、依赖包、pandoc/LibreOffice/LaTeX 与字体（--json）
python3 $S/build_docx.py report.toml               # report.md + report.toml → report.docx
python3 $S/audit_report.py report.md               # 语体、数字堆砌、引用、图表提及（.md、.docx、.tex；--blind 盲审、--json）
python3 $S/check_pdf.py report.docx --sheet        # 经 LibreOffice 渲染，逐页检查，出缩略图（写进临时目录，--out、--json）
python3 $S/check_pdf.py main.pdf --pages 5-8       # LaTeX 输出；第 5–8 页全尺寸图
python3 $S/verify_refs.py report.md                # 核对文献表（Crossref + OpenAlex 回退、撤稿与重复检查；.md/.txt/.bib/.docx；--json）
python3 $S/pdf_tools.py crop paper.pdf 4 0.08 0.12 0.92 0.55 fig.png   # 300 dpi 截图
```

## academic-ppt

帮你做学术汇报 PPT 的 agent 技能：组会、学术会议报告、课程汇报、开题与答辩，中文和英文汇报都能做。

![academic-ppt 示例页面预览](assets/academic-ppt/preview-zh.png)

*示例页面节选自 `examples/academic-ppt/example_build.py`（模拟数据）：流程图配质控剖面、STIX 公式配参数示意、大图直标配 300 m 参考线、并列对照图配配对重采样置信区间。*

### 用了技能之后有什么不同

- **先问汇报是为了什么**：场合、时长、汇报人和你最想让听众记住的发现由你来定，每题带推荐答案；不用占位符填空。你同意的话，不变的设置（汇报人与单位写法、模板、主色、语速、你提过的修改意见）存进 `.agents/academic-profile.md`，和 academic-report 共用，下次少问。
- **大纲从一句话开始**：带走的那句话就是结论页标题，问题单独一页亮出，标题串连起来读就是完整的论证。
- **图就是证据**：论文原图按 300 dpi 截取，在要比较的地方标注；不为结果好看而换数据。
- **屏上是书面语，备注是讲稿**：屏上用凝练的学术短语和带范围的论断；完整的排练稿写在备注里，没有讲者不能当作自己的话说出口的内容。
- **交付前自己检查**：审计脚本查字号、溢出、引用、模板痕迹和露馅，渲染脚本逐页出图；`evals/` 用真实的 agent 运行检验技能本身。

<details>
<summary><strong>完整功能</strong></summary>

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

</details>

### 依赖

技能里的脚本需要 Python 3.9+：

```bash
pip install python-pptx Pillow PyMuPDF matplotlib numpy
```

渲染检查还需要 LibreOffice 和 poppler-utils（`pdftoppm`、`pdffonts`、`pdftotext`）；在 Windows 上也可以用 PowerPoint + pywin32。电脑上要装有微软雅黑（或改用思源黑体），否则渲染出来的换行和 PowerPoint 不一致。有些 agent 的沙箱禁止 Unix socket，LibreOffice 会启动失败，这时在普通终端里运行渲染命令即可。

### 使用

在 agent 里直接说要做什么，agent 会按技能的描述自动调用它：

- “帮我做一个 15 分钟的组会汇报 PPT，讲我这篇论文的结果”
- “做一个课程汇报，主题是……，要回答两个问题：……”
- “检查并美化这个 PPT：talk.pptx”

也可以点名调用：Claude Code 输入 `/academic-ppt`，Codex 输入 `$academic-ppt`。

技能遇到不确定信息会先向你确认（场合、时长、汇报人信息、内容范围、模板与输出文件名等），在对话中确认大纲后，**默认只输出最终 `.pptx` 文件**（完整讲稿已内置在每页备注里；截图、构建脚本和渲染预览都放在系统临时目录并在交付前清理）。只有你明确要求时，才会额外导出 `讲稿.md`、`提示词.md`、`出处核对.md` 等附带文档。

脚本也可以单独用：

```bash
S=skills/academic-ppt/scripts
python3 $S/doctor.py                               # 一键诊断 Python、依赖包、渲染工具与字体（--json）
python3 $S/audit_deck.py talk.pptx                 # 审计（--json 输出结构化结果）
python3 $S/slide_text.py talk.pptx --headlines     # 只读提取标题串（Ghost Deck 检查；--json 输出全片文本/表格/备注）
python3 $S/render_preview.py talk.pptx             # 总览拼图；--full 出逐页大图
python3 $S/export_notes.py talk.pptx --check       # 仅统计字数与估时，不生成任何额外文件（支持 --json）
python3 $S/export_notes.py talk.pptx --cues        # 按需导出讲稿和提示词、估算时长；--stamp 写入到点时间
python3 $S/pdf_tools.py pages paper.pdf 3 6        # 翻看文献的图
python3 $S/pdf_tools.py crop paper.pdf 5 0.08 0.10 0.92 0.55 fig.png
python3 examples/academic-ppt/example_build.py demo           # 生成一场完整的示例汇报（模拟数据）；加 --lang en 生成英文示例
python3 $S/inspect_template.py school.pptx         # 查看学校模板的版式和装饰位置
```

### 自定义

- 配色和字体：`ppt_helpers.configure(accent="1C3D5A", accent2="C55A11", latin="Arial")`。
- 学校或单位模板：`ppt_helpers.new_presentation("template.pptx")` 会保留模板的母版、删掉其中的示例页。
- 审计阈值：见 `audit_deck.py` 开头的检查项说明；允许的字体用 `--fonts` 指定。

## 记住你的设置与术语表

项目里有 `.agents/academic-profile.md` 时，两个技能都会先读它：你的姓名与单位、遵循的写作规范和模板、引用格式、汇报人写法和 PPT 模板、**共用术语表**（让报告和汇报里的专有名词译法与符号保持一致），以及你以前提过的修改意见，然后只问新的。这个文件在第一轮提问之后、你同意了才建，是技能在成品之外唯一会写进你目录的文件。

## 校验与评测技能本身

`scripts/validate_skills.py` 检查 Agent Skills frontmatter、常驻 token 开销、本地文件引用以及多平台插件清单的版本一致性（GitHub Actions CI 每次推送都会连同 `python -m pytest tests` 一起自动运行）。`evals/` 用真实的 agent 运行检查技能本身：每个技能 20 条请求测 description 该不该触发（包括容易混淆的近邻请求），任务场景检查带技能的 agent 实际怎么做，例如第一次回复是否只提问、检查文件时是否没动文件、交出的文件能否通过审计。评测会调用 `claude -p`，消耗模型额度，用法见 [evals/README.md](evals/README.md)。

```bash
python3 scripts/validate_skills.py
python3 -m pytest tests
python3 evals/run_evals.py academic-report triggers --runs 3
python3 evals/run_evals.py academic-ppt tasks --baseline <旧版本的提交>
```

## 目录

```
skills/academic-report/
  SKILL.md                 流程、确认点、红线
  agents/openai.yaml       Codex 显示名与默认提示
  references/              intake（问卷）、structure（结构）、language（语言）、citations（引用）、
                           figures-tables（图表公式）、word、latex、templates（文档模板与审阅提示词）
  scripts/                 doctor.py、build_docx.py（+ report_md.py、docx_ooxml.py）、audit_report.py（+ audit_read.py、audit_language.py）、
                           check_pdf.py（+ lo_export.py）、verify_refs.py、pdf_tools.py
  assets/
    docx/                  report.toml、report.md 起步文件
    latex/zh/              main.tex（分章）、article.tex（不分章）、reportstyle.sty、chapters/、refs.bib
skills/academic-ppt/
  SKILL.md                    流程、确认点、红线
  agents/openai.yaml          Codex 的显示名和默认提示
  references/
    design-and-figures.md     页面骨架、标题论断、字号配色、版式库、禁用样式、选图与标注、学科证据页
    paper-figures.md          论文多分图、同倍率局部、剖面对比及复核
    script-and-citations.md   讲稿写法、时长、答疑准备、页脚引用与参考文献表
    templates.md              大纲、出处核对、说明、答疑、确认点清单、盲审/科研复核提示词与文献检索模板
  scripts/
    doctor.py                 依赖、渲染工具与字体诊断
    ppt_helpers.py            python-pptx 函数库
    talk_skeleton.py          生成脚本的起点
    recipes.py                各版式积木的简洁写法速查
    inspect_template.py       查看学校模板的版式、装饰与残留提示字
    slide_text.py             只读提取 .pptx/.potx 标题串（--headlines）与结构化文本（--json）
    audit_deck.py             审计
    render_preview.py         渲染与字体检查
    export_notes.py           讲稿与提示词导出、时长（--stamp 另存排练稿，--json）
    pdf_tools.py              文献翻页与截图
scripts/validate_skills.py  Agent Skills frontmatter、本地链接、脚本语法、token 开销与清单校验
CITATION.cff                仓库学术引用元数据（CFF 1.2.0）
examples/academic-report/   示例报告（模拟数据、真实文献）：docx/、latex/、docx-en/、scripts/
examples/academic-ppt/      example_build.py：模拟数据的完整示例汇报
evals/                      两个技能的行为评测与 run_evals.py
tests/                      python -m pytest tests
plugin.json                 开放 Agent Plugins 1.0.0 清单
.claude-plugin/             Claude Code 插件市场清单
.codex-plugin/              Codex CLI 原生插件清单（+ .agents/plugins/marketplace.json）
.github/workflows/ci.yml    自动运行技能校验与 pytest 的 CI
```

## 致谢

本技能参考了下列开源项目，并结合实际写课程报告、学位论文和期刊稿件的经验改写：
[WenyuChiou/academic-writing-skills](https://github.com/WenyuChiou/academic-writing-skills)（论点与证据对齐、改动分级），
[bahayonghang/academic-writing-skills](https://github.com/bahayonghang/academic-writing-skills)（中文学位论文检查），
[Gostyan/docx-skill-4-cn-paper](https://github.com/Gostyan/docx-skill-4-cn-paper)（中文 Word 排版、无框表格放公式），
[op7418/Humanizer-zh](https://github.com/op7418/Humanizer-zh) 与 [blader/humanizer](https://github.com/blader/humanizer)（AI 写作痕迹），
[lmcggg/graduate-thesis-polish-and-write-skill](https://github.com/lmcggg/graduate-thesis-polish-and-write-skill)（照范例论文写），
[dvdsosa/scientific-writing-skills](https://github.com/dvdsosa/scientific-writing-skills)，
[zepinglee/gbt7714-bibtex-style](https://github.com/zepinglee/gbt7714-bibtex-style)（GB/T 7714 BibTeX 样式，LaTeX 模板使用），
[laocao521/zh-course-paper-skill](https://github.com/laocao521/zh-course-paper-skill)（中文课程论文技能、封面开关）、
[CCandle/CarlosTexArt](https://github.com/CCandle/CarlosTexArt)（ctexart 轻量报告模板、PDF 封面插入），
以及 [Overleaf 模板库](https://www.overleaf.com/latex/templates)中的实验报告、作业、学位论文和期刊模板（各文体骨架与期刊投稿选项）。

版式依据：Alley, M., Neeley, K.A., 2005. Rethinking the design of presentation slides: a case for sentence headlines and visual evidence. Technical Communication 52(4), 417–426；Alley, M., Schreiber, M., Ramsdell, K., Muffo, J., 2006. How the design of headlines in presentation slides affects audience retention. Technical Communication 53(2), 225–234；Garner, J.K., Alley, M., 2013. How the design of presentation slides affects audience comprehension: a case for the assertion–evidence approach. International Journal of Engineering Education 29(6), 1564–1579；Naegle, K.M., 2021. Ten simple rules for effective presentation slides. PLoS Computational Biology 17(12), e1009554。

设计时参考了这些开源技能的做法，并按中文学术汇报的实际修改经验取舍：
[anthropics/skills（pptx）](https://github.com/anthropics/skills)、
[Gabberflast/academic-pptx-skill](https://github.com/Gabberflast/academic-pptx-skill)、
[ForgerWise/academic-paper-slides](https://github.com/ForgerWise/academic-paper-slides)、
[pic-wang/academic-pptx-skill](https://github.com/pic-wang/academic-pptx-skill)、
[PHY041/claude-skill-academic-ppt](https://github.com/PHY041/claude-skill-academic-ppt)、
[obra/superpowers](https://github.com/obra/superpowers)、
[K-Dense-AI/claude-scientific-skills](https://github.com/K-Dense-AI/claude-scientific-skills)、
[Imbad0202/academic-research-skills](https://github.com/Imbad0202/academic-research-skills)、
[Master-cai/Research-Paper-Writing-Skills](https://github.com/Master-cai/Research-Paper-Writing-Skills)、
[gulucaptain/Best-Paper-Writing-Skill](https://github.com/gulucaptain/Best-Paper-Writing-Skill)、
[fakerqwq/social-science-paper-writing-skill](https://github.com/fakerqwq/social-science-paper-writing-skill)、
[M1n-n9/academic-ppt-master](https://github.com/M1n-n9/academic-ppt-master)、
[chuspeeism/dashi-ppt-skill](https://github.com/chuspeeism/dashi-ppt-skill)、
[Chen-Po/research-slides-skill](https://github.com/Chen-Po/research-slides-skill)、
[xiaohan-2005/research-slides](https://github.com/xiaohan-2005/research-slides)。

## 许可证

MIT，见 [LICENSE](LICENSE)。
