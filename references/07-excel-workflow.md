# 月度汇总 Excel 工作流程

用户要求新建月度汇总或更新既有模板时读取。入口为 `scripts/survey_excel.py`，配置示例见 `assets/excel/job.example.json` 和 `assets/excel/minecraft-monthly.json`。示例中的游戏题目映射必须按实际数据核对，不直接套用。

## 材料识别

```bash
python "{SKILL_DIR}/scripts/survey_excel.py" route --text "月度汇总 Excel" --input "材料.xlsx"
python "{SKILL_DIR}/scripts/survey_excel.py" inspect --input "原始答卷.csv"
```

`route` 可重复传 `--input`；更新模板加 `--template`。逐 sheet 返回 `raw/summary/unknown`，未知材料需确认用途或拆出有效 sheet 后再计算。`inspect` 仅查看原始数据首个 sheet 的列名与行数，不代替材料识别。

- 原始答卷：通过 `inputs` 声明路径、年月、可选 sheet 和清洗说明，按配置重算。
- 已计算汇总：通过 `summary_records` 提供记录，或通过 `summary_inputs` 声明路径、sheet 和明确列映射。继承已有精度，不反推个人数据。
- 两种材料混合：同月同指标同人群冲突会阻断；先校对来源并明确选用数据，再构建，不会自动用汇总校验原始数据。

## 作业配置

job 为 JSON，`config` 可为对象或配置文件路径；所有输入、模板、配置和输出路径相对 job 所在目录解析。

- `inputs`：原始数据列表，每项含 `path`、`month`（YYYY-MM），可选 `sheet`（默认 0）、`cleaning_note`。
- `summary_inputs`：汇总数据列表，每项含 `path`、可选 `sheet`、`columns`。列映射必含 `month/metric/value/kind`，可含 `group/n`。
- `summary_records`：记录列表，每项含 `month/metric/value/kind`，可选 `group`（默认全体）、`n`。占比和 NPS 均使用比例单位，NPS 范围为 -1 至 1；未知分母填 null。
- `config.metrics`：指标 ID、显示名、类型、字段匹配与编码。类型为 `mean/nps/proportion`，多选占比必须明确分母口径。
- `config.groups`：可选的人群匹配、允许编码与选中值。
- `output`：必填 `.xlsx` 路径，父目录必须存在。
- `template`：可选的既有工作簿。
- `bindings`：模板绑定列表，含 `sheet/metric/label/label_column/header_row`；可选 `aliases/row_range/month/column/group/field`。`field` 为 `value` 或 `n`。
- `include_detail_sheets`：新建默认 true，模板更新默认 false。
- `append_only`：明确只追加标准明细时设置 true，同时设置 `include_detail_sheets=true`。

模板按行标题和已有月份表头定位；缺失或歧义会阻断，不会猜测新增月份空位，不覆盖公式单元格。

## 执行与交付

```bash
python "{SKILL_DIR}/scripts/survey_excel.py" preview --job "job.json"
python "{SKILL_DIR}/scripts/survey_excel.py" build --job "job.json"
python "{SKILL_DIR}/scripts/survey_excel.py" verify --file "月度汇总.xlsx"
```

先核对 preview 的题目映射、编码、分母和年月，再 build。preview 验证计算输入，不验证模板绑定；build 才验证绑定和工作簿。默认另存，明确覆盖时使用 `build --overwrite`，工具会备份已存在文件。禁止覆盖原始输入。

新建标准月报生成 `月度指标`、`有效样本`、`环比变化`、`口径与映射` 四张表。仅连续月份计算环比；模板更新默认只改绑定单元格，不新增标准明细。模板原有 sheet 名称由用户文件决定，不限定为某游戏的固定页签。

build 生成工作簿及同名 `.audit.json`，交付时一起保留。verify 核对文件哈希、XML、预期单元格及显示格式；这不等同于 Excel/WPS 视觉验收，也不验证未更新公式的计算结果。需检查图表、月份显示和模板公式时，应在目标办公软件中另行复核。颜色不代表统计显著性。
