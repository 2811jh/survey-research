# 下载问卷数据

平台沿用已确认的 cn/global；示例中的 `{platform}` 必须替换为该值。

## 命令

```bash
python "{SKILL_DIR}/scripts/survey_download.py" --platform {platform} download --id 问卷ID --output_dir "输出目录"
```

## 参数

| 参数 | 说明 | 默认值 |
|------|------|--------|
| `--id` | 问卷 ID（与 `--name` 二选一） | — |
| `--name` | 问卷名称，模糊匹配（与 `--id` 二选一） | — |
| `--type` | 导出类型：`both` / `text` / `quantified` | `both` |
| `--start` | 起始日期 `YYYY-MM-DD` | 问卷创建时间 |
| `--end` | 结束日期 `YYYY-MM-DD` | 当前时间 |
| `--output_dir` | 输出目录；用户指定时优先 | 桌面下 `{问卷简称}_{问卷ID}`；找不到桌面时回退工作目录并提示 |
| `--select` | 多个匹配时的选择序号（从 0 开始） | — |
| `--clean` | 仅用户明确要求清洗并确认预览后使用，详见 `03-survey-clean.md` | 只读现状，按问卷系统现有配置导出，不修改规则或开关 |
| `--skip-existing` | 仅复用旁置 manifest 的平台、问卷、类型、起止时间、清洗配置、题目结构、回收量及文件哈希全部匹配的文件；无清单或无法读取服务端清洗状态时重新下载 | 不跳过 |
| `--no-stat` | 跳过下载系统统计报表（默认同时下载统计报表） | 不跳过 |
| `--export-timeout` | 等待服务端导出完成的最长秒数（大问卷导出可能超 300s，可加大） | `300` |

## 流程

### 1. 定位问卷

**用户给了 ID** → 直接用 `--id`。

**用户给了名称** → 先搜索：

```bash
python "{SKILL_DIR}/scripts/survey_download.py" --platform {platform} search --name "关键词"
```

根据返回的 JSON：
- 匹配 1 个 → 直接用该 ID
- 匹配多个 → 用 `ask_user_question` 让用户选，选项格式：`[序号] 问卷名称 (ID: xxx, 回收: xxx份, 创建: xxx)`
- 匹配 0 个 → 告知用户，建议换关键词或提供 ID

### 2. 下载

```bash
python "{SKILL_DIR}/scripts/survey_download.py" --platform {platform} download --id 确定的ID --output_dir "目录"
```

默认导出文本+量化两种数据，全部时间范围。用户有特殊要求时用 `--type`、`--start`、`--end` 调整。

缓存为显式启用：加 `--skip-existing` 才尝试复用。每份成功下载的数据旁生成 `.manifest.json`，记录下载时间（UTC）、请求上下文及 SHA256。清单损坏、数据被修改或上下文变化均重新导出；清洗状态查询失败时跳过缓存检查，正常下载。

重复下载固定区间时，请同时指定相同的 `--start`、`--end`；不指定结束日期会使用当前时间，时间边界变化将重新下载。缓存校验不能识别服务端回收量不变的原答案修改；需要最新数据时省略 `--skip-existing`。系统统计报表仍按需重新下载。

没有明确要求清洗：直接下载，不加 `--clean`，不提交规则，不改变清洗开关。有已启用规则就按系统现状导出；已配置但停用的规则保持停用；没有规则则不额外清洗。明确要求清洗：先按 `03-survey-clean.md` 展示当前规则、拟替换内容并确认，再执行一次 `download --clean`。

### 3. 主动告知结果

下载结束后主动告知用户：问卷名称与 ID、`output_dir` 完整路径、每个实际生成文件的完整路径和大小、`cleaning` 清洗状态及具体规则、建议。不把“已配置但未启用”说成已清洗，不把查询失败说成没有规则。无法识别的条件按可取得的原始字段与值说明，不猜测含义。`partial_success` 时列明 `missing_files`，不要宣称全部完成；有 `output_warning` 时告知实际落盘位置。

## 输出格式

成功：
```json
{
  "status": "success",
  "survey_name": "《我的世界》山头服调研",
  "survey_id": 90450,
  "files": {
    "text_data": "C:\\path\\to\\survey_90450_我的世界山头服调研【文本数据】20260101-20260410.xlsx",
    "quantified_data": "C:\\path\\to\\survey_90450_我的世界山头服调研【量化数据】20260101-20260410.csv",
    "stat_data": "C:\\path\\to\\survey_90450_我的世界山头服调研_基础统计_20260101-20260410.xlsx"
  }
}
```

多个匹配：
```json
{
  "status": "multiple_matches",
  "matches": [{"id": 90450, "name": "xxx", "status": "回收中", "responses": 419}, ...]
}
```

## 大文件处理

数据量超 20000 条的问卷，服务端会返回 ZIP 压缩包（内含多个分片文件）。脚本会自动解压。
- CSV 分片：自动合并为单个 CSV
- XLSX 分片：自动合并为单个 CSV（XLSX 合并太慢，转 CSV 更实用）
- 合并需要 `pandas` + `openpyxl`，如果未安装会保留分片文件并提示
- **合并时自动过滤水印行**：服务端导出文件末尾会附加「网易内部文件，泄密必究！！！(NetEase Internal documents must be investigated for leakage!!!)」一行水印及前后空行，合并函数会自动剥离，确保数据干净
- **原始文件保留**：解压前会把 ZIP 包复制到 `_raw/` 子目录，分片合并前每份分片也会复制一份到 `_raw/`。合并完成后 `_raw/` 中保留：原始 ZIP + 全部分片，用户可随时回溯原始数据

`--type` 选择数据语义而非文件格式；文本数据可能为 XLSX，不能承诺切换 text 会得到 CSV。打不开时先核对实际格式与分片合并结果。

## ⭐ 完成状态文件（终端超时时如何判断完成）

大文件下载耗时较长，终端命令可能在脚本结束前就被截断（返回「output so far」），
此时拿不到最终 JSON。为此 `download` 会在**输出目录**写状态文件 `.download_status.json`：

| 阶段 | 内容 |
|------|------|
| 下载开始 | `{"status": "running", "survey_id": ..., "message": "下载中…"}` |
| 完成 | 覆盖为最终结果：`{"status": "success", "files": {...}, ...}` |
| 失败 | `{"status": "error"/"...", "message": "..."}` |

**判断流程（不要盲目 `dir` 轮询）**：终端被截断时，用 `read_file` 读
`{output_dir}\.download_status.json`：
- `running` → 尚未完成；后台任务等待完成通知，不重复启动或定时轮询
- `success` → 完成，从 `files` 取路径
- 其他 → 按 `message` 处理错误

## 输出目录结构示例

下载 28k 条数据的问卷（触发分片）后，输出目录的结构：

```
{输出目录}/
├── _raw/                                              ← 原始文件保留区
│   ├── survey_xxx【量化数据】xxx.csv                  ← 原始下载的 ZIP（已重命名为 .csv 但是 ZIP）
│   ├── survey_xxx【量化数据】xxx_1.csv                ← 分片 1 副本
│   └── survey_xxx【量化数据】xxx_2.csv                ← 分片 2 副本
└── survey_xxx【量化数据】xxx.csv                       ← 合并后的最终文件（去水印干净）
```

## 后续操作

下载完成后可衔接的分析流程：

- **做异动诊断**（按周/月/天/季度/自定义区间/列分桶对比各题异动）→ 读取 `06-drift-workflow.md`，
  用下载返回 JSON 中 `files.quantified_data` 的文件路径作为 `survey_drift.py analyze --file_path` 的输入。
  下载的量化数据默认带 `结束答题时间` 列，与异动诊断默认时间列对齐，无需额外配置。
- **做基础统计 / 交叉分析 / 文本分析** → 回到 SKILL.md 主流程，只执行用户请求的模块，已有相同输入结果直接复用。
