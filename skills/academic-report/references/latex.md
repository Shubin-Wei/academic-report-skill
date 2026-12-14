# LaTeX 报告（latex）

## 1. 选模板

先问用户手上有没有模板（学校、课程、期刊、课题组以前的稿件），有就用，没有再按文体选。不同文体的 LaTeX 模板差别主要在文档类和前置部分，内容写法见 `structure.md`。

| 文体 | 用什么 | 说明 |
|---|---|---|
| 学位论文，学校有官方或学生会维护的模板 | 学校模板（多为自定义 `.cls`，学位类型、语言、字体用类选项选） | 本技能只管内容、引用和自检；模板的版式不改 |
| 学位论文，学校没有模板；长篇课程报告、综述（分章） | `assets/latex/zh/main.tex`（ctexbook + reportstyle） | 封面、摘要、目录、按章编号、左题目右章名页眉 |
| 短篇课程报告、实验报告、作业、读书报告（不分章） | `assets/latex/zh/article.tex`（ctexart + reportstyle） | 节为最高一级，图表公式全文连续编号；首页表头信息或整页封面按用户选 |
| 开题报告、项目申请书 | 学校或基金给的表格模板优先；没有就用 `article.tex` 按 `structure.md` 的开题骨架写 | 很多学校的开题报告是固定表格，内容填进表格栏目 |
| 期刊稿件 | 期刊官方类文件和示例文件，用投稿版选项（下表） | 不用 reportstyle；引用样式用期刊给的 `.bst` 或 biblatex 样式 |
| 英文报告、作业 | 标准 `article`/`report` 类（或 KOMA-Script 的 `scrartcl`/`scrreprt`）加常用宏包 | reportstyle 面向中文；英文的格式要求照课程或学校 |

常见期刊类的投稿版选项（以期刊示例文件为准）：

| 类 | 投稿时 | 说明 |
|---|---|---|
| `elsarticle`（Elsevier） | `\documentclass[review,12pt,authoryear]{elsarticle}` | `review` 加大行距；`authoryear` 或 `number` 选引用方式；`doubleblind` 隐去作者 |
| `IEEEtran`（IEEE） | `[journal]` 或 `[conference]`；审稿版 `peerreview` 或 `draftclsnofoot` | `draftcls`/`draftclsnofoot` 为双倍行距 |
| `revtex4-2`（APS、AIP） | `preprint`（单栏双倍行距）/ `reprint`（双栏近似刊印版） | |
| `acmart`（ACM） | `[manuscript,review]`，双盲加 `anonymous` | 会议用 `sigconf` |
| `sn-jnl`（Springer Nature） | 类选项选参考文献样式，如 `sn-mathphys`、`sn-apa` | |

其他期刊（AGU、Copernicus、MDPI 等）照官方模板压缩包里的示例文件和说明写，投稿版的行号、双倍行距多由类选项控制。

## 2. 用 assets/latex/zh

```
main.tex            分章的报告、学位论文（ctexbook）：元数据、前置部分和章节顺序
article.tex         不分章的短报告、实验报告、作业（ctexart）
reportstyle.sty     两者共用的版式：字体、字号、页眉页脚、图表题、三线表、目录、代码框、封面、摘要、作业环境
chapters/*.tex      main.tex 的正文，每章一个文件
refs.bib            核实过的题录
figures/            图
```

LaTeX 源文件本身就是成品：复制到用户目录，只留用得上的入口文件，编译：

```bash
latexmk -xelatex main.tex          # 或 article.tex；也可 xelatex → bibtex → xelatex → xelatex
python <skill-dir>/scripts/audit_report.py main.tex
python <skill-dir>/scripts/check_pdf.py main.pdf --sheet --first 4 --out $WORKDIR   # 缩略图进工作目录
latexmk -c                         # 清掉 .aux .log 等中间文件
```

前置部分只放用户在问卷里选了的：

| 需要 | 写法 |
|---|---|
| 整页封面 | `\makecover`（字段写在 `\coverfields`） |
| 学校发的 Word 封面 | 用户填好导出 PDF，`\includecoverpdf{cover.pdf}`（需 pdfpages） |
| 首页表头信息（作业、实验报告常用） | `\renewcommand\headerline{姓名：…\quad 学号：…}` 后 `\makeheaderblock` |
| 扉页、声明 | `\makeinnertitle`、`declaration` 环境（见下） |
| 中英文摘要 | `abstractzh`、`abstracten` 环境；ctexbook 下各占一页，ctexart 下接在表头之后 |

作业用 `problem` 和 `solution` 环境，题号自动编排，“题”“解”的字样可改 `\problemname`、`\solutionname`。

`\usepackage[选项]{reportstyle}` 的选项：

| 选项 | 作用 |
|---|---|
| `authoryear`（默认） | GB/T 7714—2015 著者—出版年制，`\citep{key}` →（Oke, 1982），`\citet{key}` → Oke（1982） |
| `numeric` | GB/T 7714—2015 顺序编码制，上标 [1] |
| `gb2025` | 改用 GB/T 7714—2025 样式 |
| `nochapterpage` | 各章不另起一页（ctexbook） |
| `bysection` | 图表公式按节编号 2.1（ctexart；默认全文连续） |
| `titleheader` | 页眉只放题目（默认正文页眉左题目右章名） |
| `Roman` | 前置部分页码用大写罗马数字 I、II（默认 i、ii） |
| `appendixnodot` | 附录图表公式编号为 A1（默认 A.1） |
| `circlednotes` | 脚注编号为 ① ②（默认 1 2） |

学位论文的扉页和声明（都不编页码，放在 `\makecover` 之后）：

```latex
\renewcommand\titlepagefields{\coverfield{姓名}{} \coverfield{学号}{} \coverfield{指导教师}{姓名 职称}}
\makeinnertitle
\begin{declaration}[原创性声明]
学校规范给的声明原文，不改字。
\end{declaration}
```

规范与模板默认不同时改 `reportstyle.sty` 的对应处：页边距在 `geometry` 一行；行距 `\setstretch`；各级标题的字体、字号、对齐、缩进和段前段后在 `\ctexset` 的 `chapter`、`section`、`subsection`（如“宋体小四加粗空两格”写 `format = \songti\bfseries\zihao{-4}, indent = 2em`；“段前段后 0.5 行”写 `beforeskip`、`afterskip` 为 0.5 倍行高）；目录字体在 `\titlecontents`；英文摘要标题在 `abstracten` 环境。

参考文献的标点和著者大小写在 `reportstyle.sty` 的 `\gbtsetup{...}` 一行：默认半角标点、著者姓不大写，与多数期刊和学校范例一致；删掉这行即为 gbt7714 包按标准原文的输出。规范的字号、行距、页边距不同时，改 `reportstyle.sty` 对应的一处，不在正文里零散覆盖。

## 3. 写正文

- 章节：`\chapter{绪论}`、`\section{}`、`\subsection{}`；不编号的用 `\chapter*{}` 并手动 `\addcontentsline`。
- 图：
  ```latex
  \begin{figure}[H]
    \centering
    \includegraphics[width=0.85\textwidth]{fig3_1_decay.pdf}
    \caption{两个公园边界外降温幅度随距离的变化（模拟数据）}\label{fig:decay}
    \floatnote{注：圆圈为样带测点，实线为式~\eqref{eq:model} 的拟合曲线。}
  \end{figure}
  ```
  分图用 `subcaption` 的 `\begin{subfigure}`，或在出图时就排好分图、标好 (a)(b)。
- 表：`booktabs` 的 `\toprule`、`\midrule`、`\bottomrule`，表题在 `tabular` 之前。
- 跨页的表用 `longtable`：表题只在第一页出现，续页省略表题、右上方写“续表 2.1”、重复表头，每页以底线收口：
  ```latex
  \begin{longtable}{lcc}
    \caption{各站点的降温幅度}\label{tab:sites}\\
    \toprule 站点 & 降温幅度/°C & 距离/m \\ \midrule \endfirsthead
    \conttab{3}\\                                   % 续表 2.1，靠右
    \toprule 站点 & 降温幅度/°C & 距离/m \\ \midrule \endhead
    \bottomrule \endfoot
    \bottomrule \endlastfoot
    A1 & 2.4 & 50 \\
    ...
  \end{longtable}
  ```
  `longtable` 不是浮动体，直接写在首次提到它的段落之后。大表分块、多页书写时，每块一个 `longtable`：前一块在 `\endlastfoot` 里加 `\tabmark{3}{（接下页）}`，下一块不写 `\caption`，在 `\endfirsthead` 里写 `\tabmark{3}{续表~\ref{tab:sites}（接上页）}`，块前加 `\clearpage`；块不相邻时写“（接第~\pageref{tab:sites}~页）”。
- 脚注：`\footnote{...}`，编号样式按规范（`circlednotes` 为 ① ②）。
- 公式：`equation` 环境加 `\label{eq:...}`，正文写“式~\eqref{eq:model}”。
- 引用：`\citep{key}`、`\citet{key}`；交叉引用 `图~\ref{fig:decay}`、`表~\ref{tab:fit}`、`第~\ref{chap:methods} 章`。
- 代码附录：`\begin{lstlisting}[language=Python] ... \end{lstlisting}`，细线框、行号，每行不超过 80 字符。
- 数值与单位：直接写“5 km”“25 °C”；需要统一时可用 `siunitx`。

## 4. 参考文献库

- `refs.bib` 只放核实过的条目：从期刊官网、Crossref 或 Zotero 导出后逐条对照 PDF 首页核对作者、年份、卷期页码。`python <skill-dir>/scripts/verify_refs.py refs.bib` 批量核对有 DOI 的条目。
- 中文文献加 `language = {zh}`，作者写全名，著者—出版年制按拼音排序时需要时加 `key = {pinyin}`。
- 专有名词、缩写在题名里用花括号保护大小写：`title = {... of {Taipei} city parks}`。
- 不用 `\nocite{*}`，文献表只列正文引用过的（审计 C1）。
- 模板默认用 BibTeX + gbt7714 宏包。学校或期刊模板用 biblatex 的（如 `\usepackage[style=gb7714-2015]{biblatex}`，2025 版为 `gb7714-2025`，编译用 biber），照模板用，不换回 BibTeX；`audit_report.py` 两种 `.bbl` 都能读。
- 编译日志里的 `Citation ... undefined`、`Reference ... undefined` 要清零（`audit_report.py main.tex` 会读 `main.log` 报出）。

## 5. 版面

- 图一律 `[H]`，放在首次提到它的段落之后（`[htbp]` 会把图浮到引用之前的页顶，不用）；`[H]` 的图本页放不下时整张移到下一页，本页下部留空。`check_pdf.py` 报“段中插图”“单图占页”、图在引用之前或大片空白时，按 `figures-tables.md` §7 的顺序调整：移到后一段之后、拆段、调图大小、横排分图。
- `Overfull \hbox` 警告逐个看：表格太宽、长网址、长公式需要处理，1–2 pt 的可以忽略。
- 中文字体：本机有宋体、黑体就用，没有时回退到 TeX Live 自带的 Fandol；交给用户前用 `pdffonts main.pdf` 确认字体都已嵌入。
- 双面打印的学位论文把 `\documentclass` 的 `oneside,openany` 改为 `twoside,openright`，章从奇数页开始。

## 6. 交付

只交 `main.pdf`（或 `article.pdf`）和能编译它的源文件：入口 `.tex`、`reportstyle.sty`、`chapters/`、`refs.bib`、正文用到的图；删去 `.aux`、`.log`、`.bbl` 等中间文件（`latexmk -c`）、没用到的入口文件和图，出图脚本留在 `$WORKDIR`。用户要在 Overleaf 上改的，打包上传前确认编译器设为 XeLaTeX。
