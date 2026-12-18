# 引用与参考文献（citations）

## 1. 什么要注出处

借来的事实、数字、观点、方法、公式、图、表、照片、原话，都在出现处注明；自己的数据和推导不注。教科书常识不引，具体的推导、参数取值、经验公式要引。只读过二手文献的，注“转引自”，文献表只列读过的那篇。

**只引核实过的文献**：题录以期刊官网、PDF 首页或 Crossref 为准，不凭记忆写；引用具体结论前读过全文（只读过摘要的，只引摘要里的话，并在 `出处核对.md` 注明）。

## 2. 正文引用

先按规范或范例定格式，全篇统一。下面是常用四种。

### GB/T 7714—2015 著者—出版年制（中文报告最常用）

| 情况 | 括号式 | 叙述式 |
|---|---|---|
| 1 位著者 | （Oke, 1982）（王悦, 2022） | Oke（1982）指出…… |
| 多位著者 | （Bowler et al., 2010）（王悦等, 2022） | Bowler 等（2010）/ Bowler et al.（2010） |
| 多篇 | （Oke, 1982; Bowler et al., 2010）按年份排 | |
| 同著者同年 | （王悦等, 2022a, 2022b） | |
| 转引 | （Chang et al., 2007，转引自 Aram et al., 2019） | |

- 标准原文规定多著者只写第一著者加“et al.”或“等”；不少期刊和学校对两位著者写“和/and”（“苏某和蒋某, 2021”）。**照规范或范例，全篇统一**。
- 西文作者在中文叙述句里写“Bowler 等（2010）”还是“Bowler et al.（2010）”也照范例统一（审计 C2 查混用）。
- 括号内作者与年份之间用半角逗号加空格，多篇之间用分号；括号本身随正文用全角。

### GB/T 7714—2015 顺序编码制
- 按正文首次引用的顺序编号 [1]、[2]……；同一文献再次引用用原编号（审计 C1 查顺序）。
- **序号一律排成上标**，带方括号，紧跟在被引的著者名、观点或数据之后、句中标点之前：“……的结论^[1]^。”“Oke^[2]^指出……”。连续编号写 ^[1-3]^，不连续写 ^[1,3,5]^，同一处多个序号放在一对方括号里。
- 不把序号当作句子成分（“文献 [1] 指出”“如 [2] 所述”“据 [3]”）：改成著者加上标序号，“Oke^[1]^指出”“王悦等^[2]^认为”。
- 只有目标期刊明文规定序号与正文平排时（如 IEEE 的 [1]），或规定上标不带方括号时（如 Nature 的 text¹），照期刊。
- Word：`report.md` 里照常写 [1]，`build_docx.py` 默认排成上标（`superscript_numeric = true`）；改用户的 docx 时把序号设为上标。LaTeX：`reportstyle` 的 `numeric` 选项加载 gbt7714 的 `super`，正文只写 `\cite{key}`，不手打 [1]。审计 C3 查没上标的序号和作句子成分的序号（FAIL）；目标期刊要求平排时，`report.toml` 设 `superscript_numeric = false`，审计加 `--inline-numeric`。

### APA 7（英文报告、部分社科期刊）
(Oke, 1982)；(Smith & Lee, 2020)；三位及以上 (Bowler et al., 2010)；叙述式 Smith and Lee (2020)。直接引语加页码 (Smith, 2020, p. 12)。

### 期刊作者—年份式（Elsevier 等）
(Oke, 1982)；(Lin and Ritzwoller, 2011)；(Bowler et al., 2010)；多篇按年份用分号分隔。以目标期刊的 Guide for Authors 和近期论文为准。

## 3. 图表的出处写法

出处直接跟在图名后，写法与正文括号引用相同；**不另起“资料来源：”一行**（F2），不写“图 1a 截取”“原图据……”。

| 情况 | 中文 | 英文 |
|---|---|---|
| 原图截取（只加框、标注） | 图 2.1　研究区位置（Smith et al., 2020） | Fig. 1. Location of the study area (Smith et al., 2020). |
| 改动原图（重绘、改色、删改、合并） | ……（据 Smith et al., 2020 修改） | … (modified from Smith et al., 2020). |
| 用文献数据画数据图 | ……（数据引自 Smith et al., 2020） | … (data from Smith et al., 2020). |
| 分图来源不同 | 研究区位置与土地覆盖（(a) 据 Wang et al., 2021 修改；(b) 引自 Li, 2020） | |

表格同理，出处写在表题后或表注里。原图的英文保留时，图题用正文语言。

## 4. 参考文献表

### 通则
- 正文引用与文献表**一一对应**：引用过的都在表里，表里的都被引用过（审计 C1；LaTeX 由 BibTeX 保证）。
- 有 DOI 都写上；著者超过 3 位列前 3 位加“等”或“et al.”（GB/T 7714）；APA 7 列到第 20 位。
- 著者—出版年制：先按文种分集（中文在前，西文在后），中文按著者拼音、西文按字母，同著者按年份排；顺序编码制按编号排。
- 英文稿件引中文文献：给官方英文题目和刊名，后注 (in Chinese with English abstract) 或 (in Chinese)。
- 文献类型标识：[J] 期刊、[M] 专著、[D] 学位论文、[C] 会议录、[R] 报告、[S] 标准、[P] 专利、[N] 报纸、[EB/OL] 网页、[DS] 数据集；电子资源加 /OL。gbt7714 包对带 DOI 或 URL 的条目输出 [J/OL]，这是标准对电子资源的规定；范例只写 [J] 时照范例。

### GB/T 7714—2015 著者—出版年制示例

```
王悦, 李明, 张华, 等, 2022. 城市绿地对夏季地表温度的影响[J]. 地理学报, 77(4): 812-825. DOI: 10.xxxx/xxxx.
Bowler D E, Buyung-Ali L, Knight T M, et al., 2010. Urban greening to cool towns and cities: A systematic review of the empirical evidence[J]. Landscape and Urban Planning, 97(3): 147-155. DOI: 10.1016/j.landurbplan.2010.05.006.
Efron B, Tibshirani R J, 1993. An introduction to the bootstrap[M]. Boston, MA: Springer US.
张三, 2022. 论文题目[D]. 北京: 某某大学.
Smith J, 2019. Paper title[C]//Proceedings of the conference. City: Publisher: 12-20.
```

### GB/T 7714—2015 顺序编码制示例

```
[1] 王悦, 李明, 张华, 等. 城市绿地对夏季地表温度的影响[J]. 地理学报, 2022, 77(4): 812-825.
[2] Oke T R. The energetic basis of the urban heat island[J]. Quarterly Journal of the Royal Meteorological Society, 1982, 108(455): 1-24.
```

### APA 7 示例

```
Bowler, D. E., Buyung-Ali, L., Knight, T. M., & Pullin, A. S. (2010). Urban greening to cool towns and cities: A systematic review of the empirical evidence. Landscape and Urban Planning, 97(3), 147–155. https://doi.org/10.1016/j.landurbplan.2010.05.006
```

### 期刊作者—年份式示例（Elsevier）

```
Oke, T.R., 1982. The energetic basis of the urban heat island. Q. J. R. Meteorol. Soc. 108, 1–24. https://doi.org/10.1002/qj.49710845502
```

### GB/T 7714—2025
新版标准已发布。学校或期刊明确要求新版时再用：LaTeX 模板加 `gb2025` 选项即按 gbt7714 包的 2025 样式输出；Word 版照规范给的示例手写。与 2015 版的差异以标准原文和规范示例为准，不凭印象改。

## 5. 题录核实流程

1. 先用 `python3 <skill-dir>/scripts/verify_refs.py report.md --preview` 离线检查提取的条数、边界和重复文献（同 DOI 或高度相似题名；支持 `.md`、`.txt`、`.bib`、`.docx` 与 `--json`）。Markdown 用独立的“参考文献”或“References”标题，无编号条目间留空行；代码围栏与 HTML 注释中的示例跳过。复杂 BibTeX 宏、多个文献表可先抽成纯题录。没有提取到条目、条数不符或混入正文时先修正输入。
2. 公开题录去掉 `--preview` 查询 Crossref（未命中或出错时默认回退到 OpenAlex，可用 `--no-openalex` 关闭）。有 DOI 时按 DOI 查询，无 DOI 时按前 300 个字符或题名检索。仅核对格式、要求离线或包含未公开内容时不要发送。逐条读状态，不能用命令退出成功代替核实。
   - `OK` 表示返回的题名、年份和第一作者姓氏通过近似比对。仍需看原文能否支持具体表述。
   - `RETRACTED` 表示 Crossref 或 OpenAlex 标记该文献已撤稿，务必核实并提醒作者替换或说明。
   - `CHECK` 需核对差异。无 DOI 的 `MATCH?` 和 `UNSURE` 只是候选，确认后才补 DOI。
   - `ERROR` 和 `NOT FOUND` 记为未核实，区分网络错误与无记录。
3. Crossref 查不到的（多为中文期刊、学位论文、会议摘要）到期刊官网或知网核对，作者顺序以 PDF 首页为准。
4. 仍核不上的列进 `说明.md` 请用户确认，不猜。
5. 正文中每条引用在 `出处核对.md` 有原文摘句或图表位置，并记页码（`templates.md` §3）。

## 6. 主张与证据核对

题录对上只说明文献存在，还要从正文的每一句反查原文或数据，确认它支持到哪一步。优先查摘要、关键结果、结论、直接引语和一条引文支持多个分句的地方。数据库检索结果、搜索摘要和别的论文的参考文献表只能用来定位来源，核实要打开能直接支持这句话的材料。

| 类型 | 核对什么 |
|---|---|
| 原文结果或引语 | 页码、章节或图表行；研究对象、比较基准、分母、单位和限制条件。只读过摘要的，表述不超出摘要，分组、数值和方法细节等全文核对 |
| 自算 | 数据版本或路径、行列或筛选条件、公式或脚本；换单位后查量纲；口径不同的数字只并列，不相减相除 |
| 综合判断或解释 | 分别记下支持和不一致的证据；原文报告的相关性与本文提出的机制分开写，结论保留适用范围 |

一条引文只支持复合句的一部分时，把引用移到对应的分句，其余部分缩窄表述或补证据。交稿时分别列出题录未核实的条目和证据不足的主张（`templates.md` §4）。
