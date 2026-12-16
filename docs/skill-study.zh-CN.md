# 哪些开源技能的做法适合学术报告与汇报

2026-12-15 对照了 32 个项目的 GitHub 主页与 README，另选下文链接的技能文件细读。项目包括个人技能、工程方法、官方工具、插件目录和资源清单。本次没有逐一安装或复现第三方项目宣称的跑分。

## Star 能说明多少

取样时，[Superpowers](https://github.com/obra/superpowers) 主页约 33.9 万 Star，[Anthropic Skills](https://github.com/anthropics/skills) 约 20.8 万，[Humanizer](https://github.com/blader/humanizer) 约 8.11 万，[Supabase Agent Skills](https://github.com/supabase/agent-skills) 约 3,200。数字随时间变化，统计单位是整个仓库。一个工具集的关注度不能直接分给每个内置技能。样本也没有控制项目年龄、作者已有受众、发布渠道和潜在用户总量，所以无法用这些数字推算某条写法能带来多少 Star。

从这些项目怎么展示自己、怎样让人试用，可以提出三个可检验的解释。

1. **用户能立刻认出自己的难题。** [blader/humanizer](https://github.com/blader/humanizer) 让人拿一段现成的文字试改，[tt-a1i/archify](https://github.com/tt-a1i/archify) 用一个问题演示能得到什么图。学术场景里，“十分钟含问答，这份讲稿要删多少字”比“支持智能审计”更容易判断是否有用。
2. **第一次使用的成本低。** [mattpocock/skills](https://github.com/mattpocock/skills) 允许按需装小技能，[vercel-labs/skills](https://github.com/vercel-labs/skills) 解决不同工具的安装问题。这个仓库已经有安装方式和成品预览，欠缺的是从首页直接跑通一个能核对结果的小任务。
3. **结果便于验证和分享。** [garrytan/gstack](https://github.com/garrytan/gstack) 展示对照和验证证据，[DietrichGebert/ponytail](https://github.com/DietrichGebert/ponytail) 给出前后对比。对学术用户，别人可以重算的时间预算、能定位到原文的引文和没有被润色改掉的数字更有说服力。能否提高收藏或留存还需要真实使用数据。

## 从源码到具体改动

| 参考实现 | 值得借鉴的判断 | 在这里的取舍 |
|---|---|---|
| [Anthropic Skill Creator](https://github.com/anthropics/skills/blob/main/skills/skill-creator/SKILL.md)、[Superpowers Writing Skills](https://github.com/obra/superpowers/blob/main/skills/writing-skills/SKILL.md) | 用真实请求、近邻反例和失败场景迭代 | 复用已有触发集，增加只估时、只离线提取两项任务。脚本测试与模型表现分开解释。 |
| [Vercel React](https://github.com/vercel-labs/agent-skills/blob/main/skills/react-best-practices/SKILL.md)、[Supabase Postgres](https://github.com/supabase/agent-skills/blob/main/skills/supabase-postgres-best-practices/SKILL.md)、[Remotion 入口](https://github.com/remotion-dev/skills/blob/main/skills/remotion-best-practices/SKILL.md) | 先决定优先级和相关文件，再读细节 | 两个入口先按目标成品和操作范围分流。只查一段的引用无需先问封面，也不用跑整份版面检查。 |
| [Humanizer](https://github.com/blader/humanizer/blob/main/SKILL.md) | 修改表达时保护比较、范围、归因和不确定性 | 修正原有示例。单有“小型公园可能有降温作用”，不能润色出公园面积、距离、表号，尤其不能改成“测不到降温”。 |
| [K-Dense 引文管理](https://github.com/K-Dense-AI/scientific-agent-skills/blob/main/skills/citation-management/SKILL.md) | 把获取题录、核验元数据、处理缺失信息分开 | 增加离线提取预览。DOI 匹配只支持题录判断，主张仍要追到原文，避免把题录检索当成全文核实。 |
| [Diagram Design](https://github.com/cathrynlavery/diagram-design/blob/main/skills/diagram-design/SKILL.md)、[Anthropic PPTX](https://github.com/anthropics/skills/blob/main/skills/pptx/SKILL.md) | 先确定要表达的关系，再选择图形并检查最终文件 | 采用比较、读图与渲染检查。保留学术图源要求，不把任意涉及 PPTX 的转换请求都归到学术汇报。 |
| [Superpowers 完成前验证](https://github.com/obra/superpowers/blob/main/skills/verification-before-completion/SKILL.md) | 交付时拿出本次实际验证的结果 | 估时给出超时与最少精简量。漏稿时提示无法判断，未渲染时单列未验证项。 |

## 其余项目能教给我们的事

下表补全样本，也说明为什么有些模式没有搬进技能。

| 项目 | 观察与取舍 |
|---|---|
| [Leonxlnx/taste-skill](https://github.com/Leonxlnx/taste-skill)、[pbakaus/impeccable](https://github.com/pbakaus/impeccable)、[emilkowalski/skills](https://github.com/emilkowalski/skills) | 作品示例、视觉诊断和针对单个设计决定的反馈便于理解。学术页优先保证投影可读、尺度一致和数据可查，避免把固定视觉风格套到所有学科。 |
| [addyosmani/agent-skills](https://github.com/addyosmani/agent-skills)、[microsoft/azure-skills](https://github.com/microsoft/azure-skills) | 分阶段工作流和决策树适合复杂交付。保留新稿协商流程，局部修改不重走立项流程。 |
| [heygen-com/hyperframes](https://github.com/heygen-com/hyperframes)、[google/agents-cli](https://github.com/google/agents-cli)、[larksuite/cli](https://github.com/larksuite/cli) | 技能与 CLI 协作，命令可独立运行。把可重算的部分留给 Python，把证据是否足够的判断留给读者或审阅者。 |
| [career-ops-hq/career-ops](https://github.com/career-ops-hq/career-ops)、[coreyhaines31/marketingskills](https://github.com/coreyhaines31/marketingskills) | 持久背景与分工明确的任务入口能减少重复说明。复用现有项目偏好，仅在同意后保存，避免把本次未发表结果带进下次任务。 |
| [mvanhorn/last30days-skill](https://github.com/mvanhorn/last30days-skill) | 多来源整理有利于发现线索。讨论热度不代表学术证据强度，论文仍要查原文和方法。 |
| [prisma/skills](https://github.com/prisma/skills)、[designed-by-ai/skills](https://github.com/designed-by-ai/skills)、[flowkit-labs/skills](https://github.com/flowkit-labs/skills) | 版本、外部服务、授权和预览边界会影响第一次使用。把离线检查与外部题录查询分成两步，保留本地处理能力。 |
| [openai/plugins](https://github.com/openai/plugins)、[openai/skills](https://github.com/openai/skills) | 插件打包和技能目录解决分发问题。维持现有双技能结构，不为两项局部操作增设新的全局触发器。 |
| [juliusbrussee/caveman](https://github.com/juliusbrussee/caveman) | 减少重复上下文值得尝试。只压缩路由和重复条款，保留研究条件、反例和证据约束。字符数下降不等于调用费用同比下降。 |
| [ComposioHQ/awesome-claude-skills](https://github.com/ComposioHQ/awesome-claude-skills)、[hesreallyhim/awesome-claude-code](https://github.com/hesreallyhim/awesome-claude-code) | 分类和入口帮助发现工具。资源清单的收藏动机与单个技能的使用体验不同，不能混作同一质量指标。 |

## 如何复核这个仓库的改动

在仓库根目录执行 [README 中的两条离线命令](../README.zh-CN.md#先试一次)，再运行 `python -m pytest -q`。基线提交为 `989127f`。

| 用例 | 基线观察 | 现在的可检查结果 |
|---|---|---|
| [带二级标题的报告](../evals/academic-report/fixtures/flawed_report.md) | 原脚本输出 `0/0 OK` | 离线预览得到 1 条含“某某”的题录。空文献表报错。 |
| [示例 BibTeX](../examples/academic-report/latex/refs.bib) | 6 个末字段 DOI 全部漏读 | 提取 6 个 DOI，在线查询时 6 条元数据均匹配。没有据此判断论文全文。 |
| [混合语言的演讲测试](../tests/test_ppt_layout_and_notes.py) | 130 个英文词加中文备用页及隐藏页，错误估为 7 分 24 秒 | 只按主讲页识别语言，估时 1 分钟。 |
| [课程汇报](../evals/academic-ppt/fixtures/talk.pptx) | 原脚本只报总时长 | 1,352 字，150 字/分，8 分钟可讲 1,200 字，至少精简 152 字。 |
| [局部润色](../evals/academic-report/fixtures/para.md) | 首次独立试写仍用近义句重复空泛结尾 | 调整示例后再试，保留 100 m、2.4 °C、反向观测和“可能”，删去无证据的拔高。 |

两份 `SKILL.md` 的字符数可用 `wc -m skills/*/SKILL.md` 比较。要测触发与任务完成率，应按 [评测说明](../evals/README.md) 在相同模型和环境下与基线重复对照，并人工复核科学含义。单次试写和 `--dry-run` 均不能证明整体命中率提高。
