# Word 报告（word）

正文写在 `report.md`，封面和版式写在 `report.toml`，`build_docx.py` 生成 docx。改内容改 `report.md`，改格式改 `report.toml`，不在 Word 里手调后再重新生成（会被覆盖）。

## 1. 流程

```bash
WORKDIR=${TMPDIR:-/tmp}/academic-report/<短名>        # 工作目录，不在用户目录
cp -r <skill-dir>/assets/docx/ $WORKDIR/               # report.toml + report.md 起步文件
cd $WORKDIR                                            # report.toml 里 output 写用户目录的成品路径
python <skill-dir>/scripts/build_docx.py report.toml   # → report.docx
python <skill-dir>/scripts/audit_report.py report.md   # 语言、引用、图表（也可审 report.docx）
python <skill-dir>/scripts/check_pdf.py <用户目录>/report.docx --sheet --out $WORKDIR   # PDF 和缩略图进 $WORKDIR
# 用户要 PDF 时：--pdf <用户目录>/report.pdf（Word 里导出的更准）
```

`check_pdf.py` 用 LibreOffice 打开 docx、刷新目录和域、导出 PDF，再逐页检查。LibreOffice 的中文排版与 Word 略有出入（换行位置、个别字距），最终以用户在 Word 里打开的效果为准。

## 2. report.md 写法

| 写法 | 效果 |
|---|---|
| `# 绪论` | 一级标题（章），自动编号“1　绪论”；每章另起一页、页眉右侧显示章名 |
| `# 摘要 {-}` | 不编号的章（摘要、Abstract、参考文献、致谢）；中文文档里纯英文的章标题（`# ABSTRACT {-}`）自动加粗 |
| `# 目录 {toc}` | 目录页（Word 域，打开后更新） |
| `# 程序代码 {appendix}` | 附录章，编号“附录A　程序代码”，图表编号 A.1（`appendix_sep = ""` 时为 A1） |
| `## 研究背景`、`### 资料来源` | 二级、三级标题，编号 1.1、1.1.1（`heading_numbers = "chinese"` 时为“一、”“（一）”“1.”） |
| 空行分隔的文字 | 段落；段内可以换行，生成时合并 |
| `![图名（Smith et al., 2020）](figures/fig2_1.png){#fig:map width=0.8}` | 图，宽度为版心宽度的比例；图题自动编号 |
| `Table: 表名 {#tab:par widths=1,2,1}` 后接管道表 | 三线表；`widths` 为列宽比例；分隔行 `:---:` 居中、`---:` 右对齐，默认左对齐；表头总是居中。跨页时自动接写（见下） |
| 同一 `Table:` 下空一行再接一个管道表 | 大表分块：后一块另起一页，块尾注“（接下页）”，下一块右上写“续表 2.1（接上页）”，不重复表题 |
| `正文[^1]` 与单独一行的 `[^1]: 注释内容` | 脚注（`footnote_numbers` 设编号样式，字号 `fonts.footnote`）；脚注里不写公式 |
| `$$ T = 2\pi\sqrt{L/g} $$ {#eq:period}` | 独立公式（Word 原生公式），右侧编号 |
| `$\Delta T$` | 行内公式 |
| `@fig:map`、`@tab:par`、`@eq:period` | 交叉引用，生成“图2.1”“表3.1”“式(2.1)”；编号随图表位置自动更新 |
| `**粗体**`、`*斜体*`、`^上标^`、`~下标~`、`` `代码` `` | 行内格式（`~x~` 内不能有空格） |
| 紧跟图或表的 `注：……` | 图注、表注（五号、不缩进） |
| ```` ``` ```` 代码块 | 等宽字体、细线框，用于附录代码 |
| `\newpage` | 分页 |
| `# 参考文献 {-}` 之后的段落 | 参考文献条目（悬挂缩进），每条一段 |

- 交叉引用一律用 `@fig:` 这类标签，不手写“图 2.1”，移动图表后编号不会错。
- 中文正文里中文与数字、字母之间不打空格（Word 自动留间距）；数值与单位之间空一格（5 km）。
- 关键词行写成 `**关键词：**城市热岛；公园冷岛`（分隔符照规范），生成时顶格、不缩进，紧跟摘要正文。
- **表格接写**：表格跨页时，`build_docx.py` 生成后用 LibreOffice 排版，在跨页处把表拆开：续页不重复表题，右上方写“续表 2.1”（英文“Table 2 (continued)”），重复表头，上一页表格以底线收口；行不跨页断开。为了给 Word 与 LibreOffice 的分页差异留余量，拆分点提前一行。没有 LibreOffice 时打印 WARN，`check_pdf.py` 对没有“续表”的续页报 FAIL。生成后在 Word 里改动正文会使分页移动，改完重新生成，不在 Word 里手动挪“续表”。
- **大表分块**：列太多或项目太多、要“分割成块、多页书写”的大表，在 `report.md` 里拆成几个连续的管道表（见上表），接口处自动注“接下页”“接上页”；块不相邻时（如中间隔了别的页）在块首手写“（接第×页）”。块很短时不必分块。

## 3. report.toml 字段

```toml
lang = "zh"                 # zh | en
kind = "report"             # report | manuscript（期刊稿件：双倍行距、连续行号、标题页、图题集中列在文末）
title = "报告题目"
title_en = ""               # 封面英文题目（可选）
md = "report.md"
output = "report.docx"
template = ""               # 学校的 Word 模板（.docx/.dotx）：沿用其样式和页面设置，丢弃其示例正文

[page]
margins_cm = [2.5, 2.5, 3.0, 2.5]   # 上 下 左 右
line_spacing = 1.5                  # 倍数，或 "20pt" 固定值
chapter_new_page = true
header = "title-chapter"            # none | title（居中题目）| title-chapter（左题目右章名）
header_text = ""                    # 页眉文字，默认用题目
numbering = "chapter"               # chapter：图 2.1 | chapter-dash：图 2-1 | global：图 1
chapter_format = "{n}　{title}"     # 学位论文可用 "第{n}章　{title}"
toc_depth = 2
front_numbering = "lowerRoman"      # 摘要至正文前的页码：lowerRoman（i）| upperRoman（I）
appendix_sep = "."                  # 附录图表编号的分隔符："" 得到 图A1；不写则同正文
heading_numbers = "arabic"          # arabic：1、1.1、1.1.1 | chinese：一、（一）、1.（文科常用；两种不混用）
footnote_numbers = "decimal"        # decimal：1 2 3 | circle：① ② ③（不少中文规范要求）
continued_tables = true             # 跨页表格自动拆开写“续表”（需要 LibreOffice）

[fonts]
cjk = "宋体"
cjk_heading = "黑体"
latin = "Times New Roman"
mono = "Consolas"
body = 12            # 小四
h1 = 16              # 三号
h2 = 14              # 四号
h3 = 12              # 小四
caption = 10.5       # 五号
header = 10.5
references = 10.5
footnote = 9         # 小五
cover_title = 22     # 二号
toc1 = "黑体"         # 目录里章一级的字体（规范要求目录全用宋体时改）

[headings]           # 各级标题的覆盖项，不写用默认：font（中文字体）、bold、align（center | left）、
                     # indent（首行缩进字数）、space（段前段后行数，Word 按“行”记）
h3 = { font = "宋体", bold = true, indent = 2, space = 0.5 }

[citation]
superscript_numeric = true    # 顺序编码制的 [1] 排成上标（默认）；只有目标期刊要求平排（如 IEEE）时设为 false

[cover]                       # 不要封面就删掉整节
institution = "××大学"        # 或 logo = "figures/logo.png"、logo_width_cm = 8
doc_type = "研究生课程报告"
fields = [["课程名称", ""], ["学生姓名", ""], ["学号", ""], ["任课教师", ""]]
date = "2026年12月"

[title_page]                  # 扉页（学位论文）：中英文题目 + 字段 + 日期，不编页码
fields = [["姓名", ""], ["学号", ""], ["指导教师", "姓名 职称"]]
date = "2026年12月"

[declaration]                 # 原创性 / 诚信声明：照学校规范原文，不自拟；不编页码
title = "原创性声明"
text = """学校给的声明原文；空行分段"""
sign = ["作者签名：", "日    期：      年      月      日"]

[manuscript]                  # kind = "manuscript" 时用
authors = "First Author^a^, Second Author^b,*^"
affiliations = ["^a^ Department, University, City, Country"]
corresponding = "* Corresponding author. E-mail address: ..."
embed_figures = false         # 期刊多要求图单独上传，正文只列图题
line_numbers = true
```

字号对照：初号 42、小初 36、一号 26、小一 24、二号 22、小二 18、三号 16、小三 15、四号 14、小四 12、五号 10.5、小五 9 pt。

## 4. 按学校规范填字段与用学校模板

用户给了学校规范时，按 `规范摘录.md` 逐项填 `report.toml`：页边距、行距 → `[page]`；各部分字号 → `[fonts]`；各级标题的字体、加粗、对齐、缩进、段前段后 → `[headings]`；标题编号体系 → `heading_numbers`；前置部分页码 → `front_numbering`；图表编号 → `numbering`、`appendix_sep`；注释编号 → `footnote_numbers`；引用 → `[citation]`。在每个字段后注明对应的规范条款，便于核对。`[cover]`、`[title_page]`、`[declaration]` 只放用户在问卷里选了的，字段和声明原文由用户或规范给。


学校给了 Word 模板时设 `template = "school.dotx"`：生成的文档沿用模板的正文、标题、题注、页眉页脚样式和页面设置，丢弃模板里的示例文字；模板缺的样式（参考文献、图注、代码）按 `[fonts]` 补上。先生成一版，对照规范逐项核对，模板标题样式名不是 Word 内置的“Heading 1/标题 1”时，目录可能取不到标题，需要在模板里把章标题样式的大纲级别设为 1 级。封面如果是模板里的固定表格，删去 `[cover]`，生成后把模板封面页复制到文档最前面。

## 5. 交给用户前

- 告诉用户：在 Word 里打开后，右键目录选“更新域 → 更新整个目录”（打开时 Word 也会询问是否更新域），再导出 PDF。
- 公式用 Cambria Math 显示；Linux 预览里公式字体不同属正常。
- 缺宋体、黑体或 Times New Roman 的电脑会替换字体，`check_pdf.py` 报回退字体时，确认用户电脑上有这些字体。
- 生成时已清掉 python-docx 默认模板残留的 Courier、MS Mincho 等字体，Word 导出 PDF 不会再报“受限字体”。

## 6. 用户手改过 docx 之后

用户在 Word 里改过文字或加了批注后，**不要重新生成覆盖**。按下面处理：
- 先把用户改的内容同步回 `report.md`（`audit_report.py report.docx` 能读出全文，与 `report.md` 对比），再重新生成，交新版前备份旧版；
- 或者只做局部修改：用 python-docx 找到对应段落改 `run.text`，保留原格式，另存为新版本号。
- 批注逐条回应：属实的改，可选的列出来，不同意的写理由。
