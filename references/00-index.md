# 工作流程参考文档索引

本目录提供 `survey-research` 的执行步骤、参数和输出说明。按任务读取对应文件。

| 文件 | 适用任务 | 入口 |
|------|----------|------|
| `01-survey-cookie.md` | 认证与 Cookie 刷新 | 下载遇到认证问题时 |
| `02-survey-download.md` | 问卷下载 | 数据来源路由 B |
| `03-survey-clean.md` | 数据清洗 | 数据来源路由 B |
| `04-crosstab-workflow.md` | 交叉分析 | 阶段 3 |
| `05-text-analysis-workflow.md` | 文本分析 | 阶段 4 |
| `06-drift-workflow.md` | 时间或离散列分桶异动诊断 | 阶段 6 |
| `07-excel-workflow.md` | 月度汇总 Excel | 优先路由 |
| `08-md-report-workflow.md` | Markdown 报告生成 | 阶段 5 |
| `09-compare-workflow.md` | 多份问卷跨期对比规划 | 尚未实现，不作为可执行入口 |
| `10-html-report-workflow.md` | 显式生成 HTML 调研报告 | 阶段 5，仅明确指定 HTML 时 |

固定关键词「月度汇总 Excel」优先读取 `07-excel-workflow.md`；该分支不强制生成 Markdown 报告。

数据加载与基础统计的执行说明见 `SKILL.md` 阶段 1、2。
