# academic-report

[English](README.md) | 简体中文

学术书面报告的 agent 技能：课程报告、文献综述、实验报告、作业、课程设计与项目报告、开题报告、读书报告、实习报告、本科与硕士学位论文、期刊投稿稿件，中文或英文。采用开放的 [Agent Skills](https://agentskills.io) 格式，Claude Code、Codex、Antigravity（agy）、Gemini CLI、Cursor、GitHub Copilot、OpenCode 等读取 `SKILL.md` 的 agent 都能用。

![academic-report 生成的示例报告](assets/preview.png)

*同一份示例报告（模拟数据）分别生成的 Word 版（上，`build_docx.py`）和 LaTeX 版（下，`assets/latex/zh`）：封面、带编号公式的方法章、图与图注和三线表的结果章、GB/T 7714 参考文献表。*

它管的是整个写作过程，不只是排版：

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

## 安装

### 用 skills 命令行（推荐）

```bash
npx skills add Shubin-Wei/academic-report-skill -g     # 用户级，所有项目可用
npx skills add Shubin-Wei/academic-report-skill        # 只装到当前项目
```

用 `-a` 指定 agent，如 `-a claude-code -a codex`。更新 `npx skills update`，卸载 `npx skills remove academic-report`。

### 用 agent 自带的安装方式

- **Claude Code**：

  ```
  /plugin marketplace add Shubin-Wei/academic-report-skill
  /plugin install academic-report@academic-report
  ```

- **Codex**：

  ```
  $skill-installer install https://github.com/Shubin-Wei/academic-report-skill/tree/main/skills/academic-report
  ```

### 手动

把 `skills/academic-report/` 复制到：

| Agent | 所有项目 | 当前项目 |
|---|---|---|
| Claude Code | `~/.claude/skills/` | `.claude/skills/` |
| Codex | `~/.agents/skills/` | `.agents/skills/` |
| Antigravity | `~/.gemini/config/skills/` | `.agents/skills/` |
| Gemini CLI | `~/.gemini/skills/` | `.agents/skills/` |
| Cursor | `~/.cursor/skills/` | `.agents/skills/` |
| GitHub Copilot | `~/.copilot/skills/` | `.agents/skills/` |
| OpenCode | `~/.config/opencode/skills/` | `.agents/skills/` |

装好后新开一个会话。

### 依赖

```bash
pip install python-docx pymupdf matplotlib numpy pillow pypandoc_binary   # Python 3.11+
```

- Word 公式由 pandoc 转换（`pypandoc_binary` 自带 pandoc）。
- 渲染 `.docx` 需要 LibreOffice；目录通过 LibreOffice 自带的 Python（UNO）刷新。
- LaTeX 需要 TeX Live 或 TinyTeX（XeLaTeX、ctex、gbt7714、latexmk）。装有宋体、黑体和 Times New Roman 时使用，否则回退到 Fandol 和 TeX Gyre Termes。
- `verify_refs.py` 需要能访问 Crossref。

## 使用

直接告诉 agent 要做什么：

- “用 Word 写一份关于……的课程报告，这是课程要求和文献”
- “把这些结果写成学位论文的一章，用 LaTeX”
- “检查 report.docx 的引用和排版”

也可以点名调用：Claude Code 里 `/academic-report`，Codex 里 `$academic-report`。

脚本可以单独用：

```bash
S=skills/academic-report/scripts
python $S/build_docx.py report.toml               # report.md + report.toml → report.docx
python $S/audit_report.py report.md               # 语体、数字堆砌、引用、图表提及（.md、.docx、.tex）
python $S/check_pdf.py report.docx --sheet        # 经 LibreOffice 渲染，逐页检查，出缩略图（写进临时目录，--out 可改）
python $S/check_pdf.py main.pdf --pages 5-8       # LaTeX 输出；第 5–8 页全尺寸图
python $S/verify_refs.py report.md                # 文献表对 Crossref（.md、.txt、.bib）
python $S/pdf_tools.py crop paper.pdf 4 0.08 0.12 0.92 0.55 fig.png   # 300 dpi 截图
```

## 目录

```
skills/academic-report/
  SKILL.md                 流程、确认点、红线
  agents/openai.yaml       Codex 显示名与默认提示
  references/              intake（问卷）、structure（结构）、language（语言）、citations（引用）、
                           figures-tables（图表公式）、word、latex、templates（文档模板与审阅提示词）
  scripts/                 build_docx.py（+ report_md.py、docx_ooxml.py）、audit_report.py（+ audit_read.py、audit_language.py）、
                           check_pdf.py（+ lo_export.py）、verify_refs.py、pdf_tools.py
  assets/
    docx/                  report.toml、report.md 起步文件
    latex/zh/              main.tex（分章）、article.tex（不分章）、reportstyle.sty、chapters/、refs.bib
examples/                  同一份报告（模拟数据，文献真实并已核实）：docx/、latex/ 为中文 Word 版和 LaTeX 版，
                           docx-en/ 为英文课程报告和期刊稿件版；scripts/ 生成图和 README 预览图
tests/                     python -m pytest tests
.claude-plugin/            Claude Code 插件清单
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

## 许可

MIT，见 [LICENSE](LICENSE)。
