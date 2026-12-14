# LaTeX 报告（latex）

## 1. 选模板

| 情况 | 用什么 |
|---|---|
| 学校有官方或公认的 LaTeX 模板（如各校 thesis 模板） | 用学校模板，本技能只管内容、引用和自检 |
| 期刊稿件 | 期刊官方类文件（elsarticle、AGU、IEEEtran 等），按其示例文件写 |
| 中文课程报告、作业，或学位论文无官方模板 | `assets/latex/zh/`（ctexbook + reportstyle.sty） |

## 2. 用 assets/latex/zh

```
main.tex            元数据（题目、封面字段）和章节顺序
reportstyle.sty     全部版式：字体、字号、页眉页脚、图表题、三线表、目录、代码框、封面与摘要环境
chapters/*.tex      正文，每章一个文件
refs.bib            核实过的题录
figures/            图
```

复制整个目录到成果目录，编译：

```bash
latexmk -xelatex main.tex          # 或 xelatex → bibtex → xelatex → xelatex
python <skill-dir>/scripts/audit_report.py main.tex
python <skill-dir>/scripts/check_pdf.py main.pdf --sheet --first 4   # 从正文第一页查起
```

`\usepackage[选项]{reportstyle}` 的选项：

| 选项 | 作用 |
|---|---|
| `authoryear`（默认） | GB/T 7714—2015 著者—出版年制，`\citep{key}` →（Oke, 1982），`\citet{key}` → Oke（1982） |
| `numeric` | GB/T 7714—2015 顺序编码制，上标 [1] |
| `gb2025` | 改用 GB/T 7714—2025 样式 |
| `nochapterpage` | 各章不另起一页（作业、短报告） |
| `titleheader` | 页眉只放题目（默认正文页眉左题目右章名） |
| `Roman` | 前置部分页码用大写罗马数字 I、II（默认 i、ii） |
| `appendixnodot` | 附录图表公式编号为 A1（默认 A.1） |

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
- 表：`booktabs` 的 `\toprule`、`\midrule`、`\bottomrule`，表题在 `tabular` 之前；长表用 `longtable`。
- 公式：`equation` 环境加 `\label{eq:...}`，正文写“式~\eqref{eq:model}”。
- 引用：`\citep{key}`、`\citet{key}`；交叉引用 `图~\ref{fig:decay}`、`表~\ref{tab:fit}`、`第~\ref{chap:methods} 章`。
- 代码附录：`\begin{lstlisting}[language=Python] ... \end{lstlisting}`，细线框、行号，每行不超过 80 字符。
- 数值与单位：直接写“5 km”“25 °C”；需要统一时可用 `siunitx`。

## 4. 参考文献库

- `refs.bib` 只放核实过的条目：从期刊官网、Crossref 或 Zotero 导出后逐条对照 PDF 首页核对作者、年份、卷期页码。`python <skill-dir>/scripts/verify_refs.py refs.bib` 批量核对有 DOI 的条目。
- 中文文献加 `language = {zh}`，作者写全名，著者—出版年制按拼音排序时需要时加 `key = {pinyin}`。
- 专有名词、缩写在题名里用花括号保护大小写：`title = {... of {Taipei} city parks}`。
- 不用 `\nocite{*}`，文献表只列正文引用过的（审计 C1）。
- 编译日志里的 `Citation ... undefined`、`Reference ... undefined` 要清零（`audit_report.py main.tex` 会读 `main.log` 报出）。

## 5. 版面

- 图一律 `[H]`，放在首次提到它的段落之后；`check_pdf.py` 报“段中插图”“单图占页”或大片空白时，按 `figures-tables.md` §7 的顺序调整：移到后一段之后、拆段、调图大小、横排分图。
- `Overfull \hbox` 警告逐个看：表格太宽、长网址、长公式需要处理，1–2 pt 的可以忽略。
- 中文字体：本机有宋体、黑体就用，没有时回退到 TeX Live 自带的 Fandol；交给用户前用 `pdffonts main.pdf` 确认字体都已嵌入。
- 双面打印的学位论文把 `\documentclass` 的 `oneside,openany` 改为 `twoside,openright`，章从奇数页开始。

## 6. 交付

交 `main.pdf` 和整个源码目录（含 `reportstyle.sty`、`figures/`、`refs.bib`），删去 `.aux`、`.log` 等中间文件（`latexmk -c`）。用户要在 Overleaf 上改的，打包上传前确认编译器设为 XeLaTeX。
