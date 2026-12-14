---
name: survey-research
description: |
  Use when 用户需要问卷下载、清洗、基础统计、交叉分析、开放题分析、Markdown 或 HTML 调研报告、按时间或离散列的异动诊断，或新建月度汇总 Excel、保留模板更新满意度/NPS 汇总及检查数据与格式。
---

# 问卷研究分析

## 调度规则

本文件负责选择任务、共享上下文与决定是否生成报告；references 负责各模块的执行细节。用户明确的范围和输出要求优先于默认流程。

- 只加载命中任务的参考文件，不预读全部 references。完整目录见 `references/00-index.md`，已知入口时无需额外读索引。
- 阶段编号用于定位，不要求依次执行全部阶段。只下载、只清洗、只导出 Excel、不要报告等限制直接生效。
- 复用本轮已确认的平台、文件、题目、分组、时间范围、抽样数和输出目录。仅缺失关键条件或出现歧义时提问，不重复确认。
- 复用输入、sheet、清洗口径、时间范围、题目、分组和抽样参数均一致的已有结果；任何一项变化时仅重算受影响模块。
- 交叉与文本模块只返回结果给当前调度者，不自行启动报告。报告模块仅补充尚未完成且在用户范围内的分析，补充完成后返回报告写作，不再次启动报告模块。
- 一次任务最多生成一次综合报告。仅在用户明确要求生成 HTML 报告时走 HTML 分支，不额外生成 Markdown。未指定报告格式时，阶段 2/3/4 完成后默认生成简洁 Markdown 报告；用户明确只要数据/表格或不要报告时跳过。月度 Excel、异动诊断、字段扩充不默认生成综合报告。
- 多模块并行仅在工具支持、输入独立且输出路径不同的情况下使用；否则顺序执行。统计口径与字段歧义仍需解决后再继续。

## 功能路由

| 用户任务 | 执行入口 | 完成条件 |
|---|---|---|
| 下载问卷 | `references/02-survey-download.md` | 检查返回路径与状态；只下载则结束 |
| 服务端清洗 | `references/03-survey-clean.md` | 预览、确认、执行；清洗下载只提交一次规则 |
| 认证失败或登录诊断 | `references/01-survey-cookie.md` | 自动刷新后恢复原操作 |
| 基础统计 | 下方阶段 1、2 | 频率表与样本概况 |
| 人群交叉分析 | `references/04-crosstab-workflow.md` | 分组结果与显著性检验 |
| 开放题分析 | `references/05-text-analysis-workflow.md` | 编码明细、主题统计和 Excel |
| 按周/月/版本/渠道诊断变化 | `references/06-drift-workflow.md` | findings、结论和异动 Excel |
| 新建月度汇总或更新模板 | `references/07-excel-workflow.md` | preview、build、verify |
| Markdown 报告 | `references/08-md-report-workflow.md` | 基于已完成分析写一次报告 |
| 明确要求 HTML 报告 | `references/10-html-report-workflow.md` | 基于已核对结果渲染一份离线 HTML，不额外写 Markdown |
| 日期旁增加周/月字段 | 下方字段扩充 | 派生字段文件 |
| 多份问卷跨期对比 | `references/09-compare-workflow.md` | 按已实现能力分流，不运行规划命令 |

“月度汇总 Excel”“更新11月满意度汇总表”“用各月原始答卷生成月报”“在模板中补入本月数据”进入月度 Excel 分支。仅说“按月比较”不能直接认定为月报：要求检验异动时走异动诊断；意图不明时只确认交付物。月度 Excel 分支不进入通用原始答卷加载流程，应先按其指南区分 raw/summary/unknown。

## 执行环境与输出

`{SKILL_DIR}` 为本 skill 根目录。所有脚本通过解释器和绝对路径调用，路径加引号。Python 3.10+；依赖安装：

```bash
python -m pip install -r "{SKILL_DIR}/scripts/requirements.txt"
```

参考命令中的反斜杠续行、单引号 JSON 适用于 Bash。Windows cmd.exe 使用单行命令并转义 JSON 内的双引号：

```cmd
python -X utf8 "{SKILL_DIR}/scripts/crosstab.py" --file_path "数据.csv" --row_questions "[\"all\"]" --col_questions "[\"Q17.性别\"]" --calc_scores auto
```

- 用户指定输出位置时优先使用；否则在桌面创建 `{问卷简称}_{问卷ID}` 目录。本地文件没有问卷 ID 时用文件名简称，不编造 ID；桌面不可用时使用工作目录并告知。
- 明确传入对应脚本的输出参数：下载用 `--output_dir`，统计/交叉/文本/异动导出用 `--output_path`，字段扩充与格式转换用 `--output`，月度 Excel 用 job.output。`--output_dir` 是目录，其余输出参数是文件路径。
- 同一任务的产物放同一目录。保留计算结果、编码 JSON 和核验材料，避免报告返工时重复分析；未获授权不自动删除这些文件。
- 检查退出码、stdout 的 `status/error` 及 stderr，不能仅根据文件存在宣告成功。`refresh_cookie.py` 的结果 JSON 写 stdout，过程日志写 stderr。
- 大任务使用后台执行能力并等待完成通知，不轮询目录或重复启动。只有无法取得最终结果时，按下载指南读取状态文件并核对是否属于本次任务。

## 数据来源

### 路径 A：本地文件

原始答卷进入阶段 1；月度汇总或模板进入月度 Excel 材料识别。字段扩充和单纯报告转换直接使用其入口。

### 路径 B：问卷系统

- 国内为 `cn`（https://survey-game.163.com），海外为 `global`（https://survey-game.easebar.com）。从用户提供的链接或已确认上下文确定；仍未知时询问平台。
- 每条平台命令都在子命令前传 `--platform cn` 或 `--platform global`，后续沿用，不能因示例省略而切回国内。
- 普通下载不加 `--clean`，只读并报告系统清洗规则与开关，不改变设置。明确要求清洗时，先展示现有规则与拟替换内容，确认后直接 `download --clean`；不要先 `clean` 再重复提交。
- 下载结束主动交付输出目录和各文件的完整路径，同时说明实际使用的清洗口径；无法核实时明确标注。
- 默认重新下载。仅明确需要复用且已核对问卷、类型、时间范围、清洗口径与数据时效时使用 `--skip-existing`；清洗规则变化或要求最新数据时不使用。
- 下载结果中选择实际存在的文件：量化数据用于统计，开放题需确认所选文件确实包含原文。只下载或只清洗时结束；要求分析时再进入对应模块。
- 认证刷新由脚本处理，不要求用户复制凭据。认证仍失败时按认证指南排查，不输出 cookie 内容。

## 阶段 1：数据加载与理解

```bash
python "{SKILL_DIR}/scripts/load_and_classify.py" --file_path "原始答卷路径"
```

返回 `single_choice/multi_choice/matrix_scale/text/meta/valid_for_crosstab`。已有相同输入的分类结果时直接复用。仅在需要交叉分析时确定分组变量，仅在需要文本分析时确定文本列；用户已明确的范围不再追问。不将题号或数值频数当作选项语义定义。

## 阶段 2：基础统计

下载返回的 `files.stat_data` 存在且时间、清洗口径一致时可复用。用户要求本地重算、原始文件来自本地、系统统计缺失或口径不明时执行：

```bash
python "{SKILL_DIR}/scripts/basic_stats.py" --file_path "原始答卷路径" --output_path "输出目录/基础统计.xlsx"
```

检查输出 Excel 和 JSON 摘要，记录每题有效分母；Top3 摘要不能替代完整分布。统计完成后交回调度规则决定是否写报告。

## 阶段 3、4、5、6

分别对应交叉分析、文本分析、报告、异动诊断，按功能路由表读取唯一对应指南。阶段 5 可复用阶段 2/3/4 的结果；阶段 6 为独立分支，不要求先跑这些阶段。

## 字段扩充

仅用户要求增加周/月列时使用；按月异动或月度 Excel 不需要预先扩充字段。

```bash
python "{SKILL_DIR}/scripts/enrich_columns.py" --file_path "量化数据.csv" --date_cols "结束答题时间" --add-week --add-month --output "输出目录/带周月.csv"
```

`--date_cols` 可传多列，默认 `结束答题时间`。两个开关均未传时同时增加周和月；新列放在对应日期列右侧，名称为 `{日期列名}_周/月`。省略 `--output` 时默认原文件名加 `_带周月`。检查返回的 `output_path/rows/columns_added/week_distribution`。

## 交付

列出实际生成的文件、关键结果与未解决限制。最多提供三项与当前任务直接相关的后续选择，无相关项则省略。不要重复输出全部能力菜单，不将规划能力当作现成功能推荐。
