#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
网易问卷数据自动下载工具
从 survey-game.163.com 自动下载问卷原始数据（文本数据 + 量化数据）

使用方式:
  # 初始化 Cookie
  python survey_download.py init --survey_token "xxx" --jsessionid "xxx"

  # 检查认证状态
  python survey_download.py check

  # 按名称搜索问卷
  python survey_download.py search --name "山头服调研"

  # 按 ID 下载（文本+量化，全部时间范围）
  python survey_download.py download --id 90394

  # 按名称下载
  python survey_download.py download --name "山头服调研"

  # 指定导出类型和时间范围
  python survey_download.py download --id 90394 --type text --start 2026-01-01 --end 2026-03-17

  # 多个匹配时，指定选择序号
  python survey_download.py download --name "调研" --select 0
"""

import argparse
import json
import os
import re
import sys
import time
import requests
from datetime import datetime, timedelta
from urllib.parse import unquote


# ─── 常量配置 ────────────────────────────────────────────────────────────────

# 双平台支持：国内(cn) / 国外(global)，平台键名与 survey-checker 保持一致
PLATFORMS = {
    "cn": {
        "base_url": "https://survey-game.163.com",
        "domain": "survey-game.163.com",
        "label": "国内",
    },
    "global": {
        "base_url": "https://survey-game.easebar.com",
        "domain": "survey-game.easebar.com",
        "label": "国外",
    },
}
DEFAULT_PLATFORM = "cn"

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))


def _config_file(platform="cn"):
    """按平台返回 config 文件路径（与 survey-checker/refresh_cookie.py 保持一致）"""
    if platform == "cn":
        return os.path.join(_SCRIPT_DIR, "config.json")
    return os.path.join(_SCRIPT_DIR, f"config_{platform}.json")


# 向后兼容
CONFIG_FILE = _config_file("cn")

# API 端点
API_SURVEY_LIST = "/view/survey/list"
API_QUESTION_LIST = "/view/survey_stat/get_question_list"
API_CREATE_TIME = "/view/survey_stat/create_time"
API_EXPORT_PAPERS = "/view/survey_stat/export_papers"
API_EXPORT_STATUS = "/view/survey_stat/export_status"
API_DOWNLOAD = "/view/survey_stat/download_papers"
API_QUESTION_DETAIL = "/view/question/list"          # 含选项详情
API_SET_DC_CONDITION = "/view/data_clean/set_dc_condition"
API_GET_DC_CONDITION = "/view/data_clean/get_dc_condition"

# 额外字段：全选
DEFAULT_DIMEN = (
    "country,province,city,url,refer_domain,refer,"
    "isp,browser_name,mobile,mobile_brand,device_name,"
    "full_paper,survey_user_id"
)

DEFAULT_HEADERS = {
    "accept": "application/json, text/javascript, */*; q=0.01",
    "accept-language": "zh-CN,zh;q=0.9,en;q=0.8",
    "content-type": "application/json",
    "x-requested-with": "XMLHttpRequest",
    "user-agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/145.0.0.0 Safari/537.36 Edg/145.0.0.0"
    ),
}


# ─── 辅助函数 ────────────────────────────────────────────────────────────────

def _log(msg):
    """输出日志到 stderr（不影响 stdout 的 JSON 输出）"""
    print(f"[survey_download] {msg}", file=sys.stderr, flush=True)


def _json_output(data):
    """统一 JSON 输出到 stdout"""
    print(json.dumps(data, ensure_ascii=False, indent=2))


def _parse_traps(s):
    """解析 --traps 参数：None → None；"all" → "all"；"7,9,10" → {7,9,10}"""
    if not s:
        return None
    s = s.strip()
    if s.lower() == "all":
        return "all"
    out = set()
    for part in s.replace("，", ",").split(","):
        part = part.strip()
        if part.isdigit():
            out.add(int(part))
    return out or None


STATUS_FILENAME = ".download_status.json"


def _write_status(output_dir, data):
    """
    将下载状态/最终结果写入 {output_dir}/.download_status.json。

    用途：大文件下载耗时长，调用方（agent）的终端可能在脚本结束前超时截断 stdout，
    导致拿不到最终结果 JSON。此时调用方只需读取该状态文件即可确定性地判断：
    是否完成、成功与否、产物文件路径，无需盲目轮询目录。
    """
    if not output_dir:
        return
    try:
        os.makedirs(output_dir, exist_ok=True)
        payload = dict(data)
        payload["updated_at"] = time.strftime("%Y-%m-%d %H:%M:%S")
        path = os.path.join(output_dir, STATUS_FILENAME)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
    except Exception as e:
        _log(f"WARNING: failed to write status file: {e}")


def _strip_html(text):
    """去除 HTML 标签，返回纯文本"""
    return re.sub(r'<[^>]+>', '', text or '').strip()


def _safe_name(name, max_len=20):
    """将问卷名称转换为安全的文件名片段（去书名号、非法字符，截断）"""
    if not name:
        return ""
    # 去除书名号和中文括号
    name = re.sub(r'[《》「」『』【】〔〕]', '', name)
    # 去除文件名非法字符
    name = re.sub(r'[\\/:*?"<>|]', '', name)
    # 空白/连字符转下划线，合并多个下划线
    name = re.sub(r'[\s\-]+', '_', name.strip())
    name = re.sub(r'_+', '_', name).strip('_')
    return name[:max_len]


def _desktop_directory():
    if os.name == 'nt':
        import winreg
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                               r'Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders') as key:
                return winreg.ExpandEnvironmentStrings(winreg.QueryValueEx(key, 'Desktop')[0])
        except OSError:
            pass
    return os.path.join(os.path.expanduser('~'), 'Desktop')


def _comparable_clean_rule(rule):
    if not isinstance(rule, dict) or not isinstance(rule.get('and'), list):
        return rule
    return dict(rule, **{'and': [
        dict(clause, values=[str(clause['values'][0])])
        if (isinstance(clause, dict) and clause.get('name') == 'TIME_SPAN'
            and isinstance(clause.get('values'), list) and len(clause['values']) == 1
            and type(clause['values'][0]) is int)
        else clause for clause in rule['and']
    ]})


def _describe_clean_rules(conditions, questions=()):
    question_map = {str(q.get('id')): q for q in questions}
    operators = {'LT': '小于', 'LE': '小于等于', 'GT': '大于', 'GE': '大于等于', 'EQ': '等于', 'NE': '不等于'}
    rules = []
    for condition in conditions:
        clauses = condition.get('and') if isinstance(condition, dict) else None
        if not isinstance(clauses, list) or not clauses or not all(isinstance(c, dict) for c in clauses):
            rules.append(f'未识别规则：{json.dumps(condition, ensure_ascii=False)}')
            continue
        parts = []
        for clause in clauses:
            name, op, values = clause.get('name'), clause.get('op'), clause.get('values')
            relation = operators.get(op, str(op))
            if name == 'ALL_ANSWER' and op == 'EQ' and not values:
                parts.append('所有选择题选同一选项')
            elif name == 'TIME_SPAN' and isinstance(values, list) and len(values) == 1:
                parts.append(f'答题时间{relation} {values[0]} 秒')
            else:
                question = question_map.get(str(name), {})
                title = _strip_html(question.get('title')) or f'字段 {name}'
                options = {str(o.get('id')): _strip_html(o.get('title') or o.get('content'))
                           for o in question.get('options') or []}
                labels = [options.get(str(v)) or str(v) for v in values] if isinstance(values, list) else [str(values)]
                parts.append(f'{title} {relation} {"、".join(labels)}')
        rules.append(' 且 '.join(parts))
    return rules


def _cleaning_summary(response, questions=()):
    data = response.get('data') if isinstance(response, dict) and response.get('resultCode') == 100 else None
    if not isinstance(data, dict) or data.get('enabled') not in (0, 1) or not isinstance(data.get('conditions'), list):
        return {'status': 'unknown', 'enabled': None, 'conditions': None, 'rules': [],
                'recommendation': '未能核实清洗口径，建议在问卷系统确认后再用于正式分析。'}
    conditions = data['conditions']
    enabled = bool(data['enabled'])
    if not conditions:
        status, advice = 'none', '未配置规则。本次不新增清洗；如需筛除无效答卷，可先预览候选规则。'
    elif enabled:
        status, advice = 'active', '沿用已启用规则；跨期比较前建议核对各期清洗口径。'
    else:
        status, advice = 'disabled', '规则已保存但未启用，本次不启用；如需清洗，请先核对规则。'
    return {'status': status, 'enabled': enabled, 'conditions': conditions,
            'rules': _describe_clean_rules(conditions, questions), 'recommendation': advice}


def _read_cleaning(client, survey_id, questions=()):
    try:
        return _cleaning_summary(client.get_clean_conditions(survey_id), questions)
    except (requests.RequestException, ValueError):
        return _cleaning_summary(None)


def _detect_encoding(filepath, sample_size=8192):
    """检测 CSV 文件编码"""
    with open(filepath, 'rb') as f:
        raw = f.read(sample_size)
    # UTF-8 BOM
    if raw.startswith(b'\xef\xbb\xbf'):
        return 'utf-8-sig'
    # 尝试 UTF-8
    try:
        raw.decode('utf-8')
        return 'utf-8'
    except UnicodeDecodeError:
        return 'gbk'


def _is_watermark_line(text):
    """检测一行是否为问卷系统下载文件的页脚水印。

    服务端导出的 CSV/XLSX 末尾会附加一行水印：
      网易内部文件，泄密必究！！！(NetEase Internal documents must be investigated for leakage!!!)
    及其前后的若干空行。合并分片时这些行会污染数据，需要过滤。

    采用「整条水印拼接」匹配，避免误伤含 'leakage' / 'internal' 等英文单词
    的真实用户答案。两段水印来自原文不同语言部分，命中任一即视为水印行。

    text: 字符串（CSV 行或 XLSX 行的拼接文本）
    """
    if not text:
        return False
    s = str(text)
    # 整条水印拼接（中英两段，命中任一即视为水印）
    watermark_patterns = (
        "网易内部文件，泄密必究",                         # 中文段
        "NetEase Internal documents must be investigated",  # 英文段
    )
    return any(p in s for p in watermark_patterns)


def _merge_csv_files(file_list, output_path):
    """
    合并多个 CSV 分片文件为一个文件。
    第 2 个及以后的文件跳过表头行。
    自动过滤每个分片末尾的水印行（"网易内部文件，泄密必究！！！"）和连续空行。
    """
    file_list.sort()
    encoding = _detect_encoding(file_list[0])
    _log(f"Merging {len(file_list)} CSV files (encoding: {encoding})...")
    total_lines = 0
    skipped_watermark = 0
    skipped_blank = 0
    # 先写临时文件：output_path 可能与分片 0 同名（ZIP 内首个分片无序号），
    # 直接以 'w' 打开会截空分片 0，末尾删除分片时还会把合并产物一起删掉
    tmp_path = output_path + ".merging.tmp"
    with open(tmp_path, 'w', encoding='utf-8-sig', newline='') as out:
        for i, fpath in enumerate(file_list):
            with open(fpath, 'r', encoding=encoding) as inp:
                # 整个分片读完后再写出，便于剥离末尾的水印 + 空行
                lines = inp.readlines()
            # 从末尾向前剥离水印行 + 空行 + 仅含分隔符的空 CSV 行
            while lines:
                last = lines[-1].rstrip('\r\n')
                stripped = last.replace(',', '').replace('"', '').strip()
                if _is_watermark_line(last):
                    lines.pop()
                    skipped_watermark += 1
                    continue
                if stripped == '':
                    lines.pop()
                    skipped_blank += 1
                    continue
                break
            for j, line in enumerate(lines):
                if i > 0 and j == 0:
                    continue  # 后续文件跳过表头
                # 即便不在末尾，行内若命中水印关键字也丢弃
                if _is_watermark_line(line):
                    skipped_watermark += 1
                    continue
                out.write(line)
                total_lines += 1
    if skipped_watermark or skipped_blank:
        _log(f"  Cleaned: {skipped_watermark} watermark line(s), {skipped_blank} trailing blank line(s)")
    # 删除原始分片（跳过与输出路径相同的文件，防止误删合并产物）
    for f in file_list:
        try:
            if os.path.abspath(f) == os.path.abspath(output_path):
                continue
            os.remove(f)
        except OSError:
            pass
    os.replace(tmp_path, output_path)
    merged_size = os.path.getsize(output_path)
    _log(f"Merged CSV: {output_path} ({total_lines:,} rows, {merged_size:,} bytes)")
    return output_path


def _clean_shard_dataframe(df):
    """清理单个 XLSX 分片的 DataFrame：移除末尾水印行 + 末尾全空行。

    水印示例（出现在某一列的某个单元格里）：
      "网易内部文件，泄密必究！！！(NetEase Internal documents must be investigated for leakage!!!)"

    返回清理后的 DataFrame。
    """
    if df is None or len(df) == 0:
        return df
    try:
        import pandas as pd  # noqa: F401
    except ImportError:
        return df
    n_before = len(df)
    # 把每一行所有单元格拼成一行字符串，用于水印检测
    row_text = df.astype(str).fillna('').agg(' '.join, axis=1)
    # 标记水印行
    is_watermark = row_text.apply(_is_watermark_line)
    df = df[~is_watermark].reset_index(drop=True)
    # 移除末尾连续的全空行
    while len(df) > 0 and df.iloc[-1].isna().all():
        df = df.iloc[:-1]
    n_after = len(df)
    if n_before != n_after:
        _log(f"    Cleaned shard: dropped {n_before - n_after} watermark/blank row(s)")
    return df


def _merge_xlsx_files(file_list, output_path):
    """
    合并多个 XLSX 分片文件为一个 CSV 文件（大文件 XLSX 合并太慢，转为 CSV 更实用）。
    需要 pandas。读取引擎优先级：calamine（Rust，最快）→ openpyxl（通用）。
    output_path: 原始目标路径（.xlsx），会自动改为 .csv

    每个分片读取后会自动过滤末尾水印行（网易内部文件，泄密必究!!!）和全空行。
    """
    try:
        import pandas as pd
    except ImportError:
        _log("WARNING: pandas not installed, cannot merge XLSX files. Keeping split files.")
        _log("  Install with: pip install pandas openpyxl")
        return None

    # 选择最快的可用引擎
    engine = 'openpyxl'  # 默认
    try:
        import python_calamine  # noqa: F401
        engine = 'calamine'
    except ImportError:
        pass

    # 将输出路径改为 .csv
    csv_output = os.path.splitext(output_path)[0] + ".csv"
    file_list.sort()
    total_size_mb = sum(os.path.getsize(f) for f in file_list) / 1024 / 1024
    _log(f"Merging {len(file_list)} XLSX files → CSV (total {total_size_mb:.1f} MB, engine={engine})...")
    if total_size_mb > 40:
        est_min = max(1, round(total_size_mb / 40))
        _log(f"  ⏳ 大文件合并预计约 {est_min}-{est_min + 1} 分钟；若终端提前返回，请读取输出目录下 {STATUS_FILENAME} 判断是否完成。")

    try:
        # 对于大文件（>15MB），采用流式写入避免内存峰值
        if total_size_mb > 15:
            _log(f"  Large files detected, using streaming merge...")
            header_written = False
            total_rows = 0
            with open(csv_output, 'w', encoding='utf-8-sig', newline='') as out_f:
                import csv
                writer = None
                for fpath in file_list:
                    _log(f"  Reading: {os.path.basename(fpath)} ({os.path.getsize(fpath)/1024/1024:.1f} MB)...")
                    chunks = pd.read_excel(fpath, engine=engine, header=0 if not header_written else 0)
                    chunks = _clean_shard_dataframe(chunks)
                    if not header_written:
                        chunks.to_csv(out_f, index=False, header=True, lineterminator='\n')
                        header_written = True
                    else:
                        chunks.to_csv(out_f, index=False, header=False, lineterminator='\n')
                    total_rows += len(chunks)
                    _log(f"    → {len(chunks):,} rows read")
            _log(f"  Total: {total_rows:,} rows")
        else:
            dfs = []
            for fpath in file_list:
                _log(f"  Reading: {os.path.basename(fpath)}...")
                df = pd.read_excel(fpath, engine=engine)
                df = _clean_shard_dataframe(df)
                dfs.append(df)
            merged = pd.concat(dfs, ignore_index=True)
            total_rows = len(merged)
            _log(f"  Writing merged CSV ({total_rows:,} rows)...")
            merged.to_csv(csv_output, index=False, encoding='utf-8-sig')

        # 删除原始分片
        for f in file_list:
            os.remove(f)
        merged_size = os.path.getsize(csv_output)
        _log(f"Merged: {csv_output} ({total_rows:,} rows, {merged_size:,} bytes)")
        return csv_output
    except Exception as e:
        _log(f"WARNING: XLSX merge failed: {e}. Keeping split files.")
        return None


# ─── 自动清洗规则引擎 ────────────────────────────────────────────────────────

# 年龄选项分类关键词
_AGE_YOUNG_KEYWORDS = ['14岁', '15', '16', '17', '岁以下']  # 18岁以下
_AGE_OLD_KEYWORDS = ['30', '35', '40', '45', '50', '岁以上']            # 30岁以上

# 职业选项分类关键词
_JOB_STUDENT_KEYWORDS = ['小学', '初中', '高中']
_JOB_WORKING_KEYWORDS = [
    '国企', '事业单位', '公务员', '民营', '私企', '外企',
    '专业技术', '医生', '教师', '律师', '商场', '餐饮', '运输', '服务业',
    '车间', '制造业', '生产', '个体户', '私营企业主', '农林牧渔',
    # 注：「自由职业/自雇/自媒体」和「无固定工作/兼职」不计入工作人群
    # —— 这些状态与年龄冲突的关联性弱，且学生也可能填此类
]

# 满意度/NPS 识别关键词
_SATISFACTION_KEYWORDS = ['满意', '满意度']
_NPS_KEYWORDS = ['推荐', 'NPS', 'nps', '净推荐']

# 陷阱选项识别：门控追问题里「否定型」互斥选项的文本特征
# （如「我认为XX没有问题」「以上都没有」——与"进入追问=有不满"的前提自相矛盾）
_TRAP_NEGATION_KEYWORDS = [
    '没有问题', '没问题', '都没有', '以上都没有', '以上均无', '均没有',
    '没有以上', '没有任何问题', '不涉及', '均无', '没有遇到', '都不',
]


def _classify_options(options, keywords):
    """从选项列表中筛选出包含任一关键词的选项 ID"""
    matched = []
    for opt in options:
        text = opt.get('text', '')
        if any(kw in text for kw in keywords):
            matched.append(opt['id'])
    return matched


def _find_question_by_keywords(questions, keywords):
    """从题目列表中找到标题包含任一关键词的题目"""
    for q in questions:
        title = _strip_html(q.get('title', ''))
        if any(kw in title for kw in keywords):
            return q
    return None


def _is_scale_question(question):
    """判断是否为量表题（选项为纯数字或 0-10 / 1-5 类型）"""
    options = question.get('options') or []
    if not options:
        return False
    texts = [o.get('text', '').strip() for o in options]
    try:
        nums = [int(t) for t in texts if t]
        return len(nums) >= 5  # 至少5个数字选项才算量表
    except ValueError:
        return False


def _get_scale_option_ids(options, value_range):
    """获取量表题中指定数值范围的选项 ID"""
    matched = []
    for opt in options:
        text = opt.get('text', '').strip()
        try:
            val = int(text)
            if val in value_range:
                matched.append(opt['id'])
        except ValueError:
            continue
    return matched


def _q_index(q):
    """题目题号（index），尽量返回 int，无法解析时原样返回。"""
    v = q.get('index')
    try:
        return int(v)
    except (TypeError, ValueError):
        return v


def detect_trap_options(questions):
    """
    识别「陷阱选项」。

    定义：某追问题只有在玩家先在父题选了某个"不满 / 有问题"选项后才会被
    显示（被父题的 `logic` 门控），而该追问题里又存在一个 `mutex=1` 的互斥
    选项，且文本是"否定型"（如「我认为XX没有问题」「以上都没有」）。
    玩家既进入了追问（说明确有不满），又勾选"没问题" → 自相矛盾，属无效作答。

    返回: [{
        "index": 追问题题号, "question_id", "question_title"(简短),
        "option_id", "option_text",
        "gated_by_index": 父题题号, "gated_by_options": [触发它显示的父题选项文本],
    }, ...]
    """
    by_id = {q.get('id'): q for q in questions}

    # 1. 建立「被门控追问题 id -> [ (父题, 触发其显示的父题选项ids) ... ]」映射
    #    一个追问题可能被多个父题门控（如同时被满意度矩阵低分 + 不满多选选项触发）
    gated = {}
    for q in questions:
        for L in (q.get('logic') or []):
            opt_ids = L.get('options') or []
            for tqid in (L.get('questions') or []):
                gated.setdefault(tqid, []).append({"parent": q, "option_ids": set(opt_ids)})

    def _gate_labels(parents):
        """把门控父题整理成可读列表：['Q6:社交体验不好', 'Q3', ...]"""
        labels = []
        for p in parents:
            parent = p["parent"]
            pidx = _q_index(parent)
            p_opts = parent.get('options') or []
            texts = [
                _strip_html(po.get('text'))[:20]
                for po in p_opts if po.get('id') in p["option_ids"]
            ]
            # 忽略纯数字（矩阵量表分值）作为标签，避免显示 "1/2/3"
            texts = [t for t in texts if not t.isdigit()]
            labels.append(f"Q{pidx}:{texts[0]}" if texts else f"Q{pidx}")
        return labels

    traps = []
    for qid, parents in gated.items():
        q = by_id.get(qid)
        if not q:
            continue
        for o in (q.get('options') or []):
            is_mutex = str(o.get('mutex')) in ('1', 'True', 'true')
            text = _strip_html(o.get('text'))
            if is_mutex and any(k in text for k in _TRAP_NEGATION_KEYWORDS):
                gate_labels = _gate_labels(parents)
                traps.append({
                    "index": _q_index(q),
                    "question_id": qid,
                    "question_title": _strip_html(q.get('title'))[:40],
                    "option_id": o.get('id'),
                    "option_text": text,
                    "gated_by": gate_labels,
                    "gated_by_summary": " / ".join(gate_labels),
                })
    traps.sort(key=lambda t: t["index"] if isinstance(t["index"], int) else 9999)
    return traps


def build_clean_conditions(questions, include_trap_indices=None):
    """
    根据问卷题目结构，自动构建清洗条件。

    include_trap_indices: 需要一并剔除的陷阱题题号集合，或字符串 "all"（全部）；
        None 表示不应用任何陷阱条件（仅在预览中列出候选）。

    返回: {
        "conditions": [...],           # 可直接传给 set_dc_condition 的条件列表
        "rules_applied": [...],        # 已应用的规则描述
        "rules_skipped": [...],        # 跳过的规则及原因
        "trap_candidates": [...],      # 检测到的陷阱选项候选（供用户勾选）
    }
    """
    conditions = []
    rules_applied = []
    rules_skipped = []

    # ── 规则 ①：答题时间 < 30 秒 ─────────────────────────────────────────
    conditions.append({"and": [{"name": "TIME_SPAN", "op": "LT", "values": [30]}]})
    rules_applied.append("① 剔除答题时间 < 30秒")

    # ── 规则 ②：所有选择题选同一选项 ──────────────────────────────────────
    conditions.append({"and": [{"name": "ALL_ANSWER", "op": "EQ", "values": []}]})
    rules_applied.append("② 剔除所有选择题选同一选项")

    # ── 查找人口学题目 ───────────────────────────────────────────────────
    age_q = _find_question_by_keywords(questions, ['年龄'])
    job_q = _find_question_by_keywords(questions, ['职业'])
    sat_q = _find_question_by_keywords(questions, _SATISFACTION_KEYWORDS)
    nps_q = _find_question_by_keywords(questions, _NPS_KEYWORDS)

    # ── 规则 ③：年龄 < 20 且 职业为工作人群 ──────────────────────────────
    if age_q and job_q:
        age_opts = age_q.get('options') or []
        job_opts = job_q.get('options') or []
        young_ids = _classify_options(age_opts, _AGE_YOUNG_KEYWORDS)
        working_ids = _classify_options(job_opts, _JOB_WORKING_KEYWORDS)
        if young_ids and working_ids:
            conditions.append({
                "and": [
                    {"name": age_q['id'], "op": "EQ", "values": young_ids},
                    {"name": job_q['id'], "op": "EQ", "values": working_ids},
                ]
            })
            rules_applied.append(f"③ 剔除年龄<18岁 且 职业为工作人群（不含自由职业/自雇/无固定工作/兼职）（年龄题: {_strip_html(age_q['title'])[:20]}，职业题: {_strip_html(job_q['title'])[:20]}）")
        else:
            rules_skipped.append("③ 年龄-职业冲突：未能匹配到足够的年轻选项或工作选项")
    else:
        missing = []
        if not age_q:
            missing.append("年龄题")
        if not job_q:
            missing.append("职业题")
        rules_skipped.append(f"③ 年龄-职业冲突：未找到{'/'.join(missing)}（跳过）")

    # ── 规则 ④：职业为学生（小/初/高）且 年龄 ≥ 30 ─────────────────────
    if age_q and job_q:
        age_opts = age_q.get('options') or []
        job_opts = job_q.get('options') or []
        student_ids = _classify_options(job_opts, _JOB_STUDENT_KEYWORDS)
        old_ids = _classify_options(age_opts, _AGE_OLD_KEYWORDS)
        if student_ids and old_ids:
            conditions.append({
                "and": [
                    {"name": job_q['id'], "op": "EQ", "values": student_ids},
                    {"name": age_q['id'], "op": "EQ", "values": old_ids},
                ]
            })
            rules_applied.append(f"④ 剔除职业为学生(小/初/高) 且 年龄≥30岁")
        else:
            rules_skipped.append("④ 职业-年龄冲突：未能匹配到足够的学生选项或30+选项")
    else:
        missing = []
        if not age_q:
            missing.append("年龄题")
        if not job_q:
            missing.append("职业题")
        rules_skipped.append(f"④ 职业-年龄冲突：未找到{'/'.join(missing)}（跳过）")

    # ── 规则 ⑤：满意度与NPS冲突（仅当两题都存在时）────────────────────
    if sat_q and nps_q and _is_scale_question(sat_q) and _is_scale_question(nps_q):
        sat_opts = sat_q.get('options') or []
        nps_opts = nps_q.get('options') or []
        # 低满意(1分) + 高推荐(9-10分)
        low_sat_ids = _get_scale_option_ids(sat_opts, {1})
        high_nps_ids = _get_scale_option_ids(nps_opts, {9, 10})
        if low_sat_ids and high_nps_ids:
            conditions.append({
                "and": [
                    {"name": sat_q['id'], "op": "EQ", "values": low_sat_ids},
                    {"name": nps_q['id'], "op": "EQ", "values": high_nps_ids},
                ]
            })
        # 高满意(5分) + 低推荐(0-1分)
        high_sat_ids = _get_scale_option_ids(sat_opts, {5})
        low_nps_ids = _get_scale_option_ids(nps_opts, {0, 1})
        if high_sat_ids and low_nps_ids:
            conditions.append({
                "and": [
                    {"name": sat_q['id'], "op": "EQ", "values": high_sat_ids},
                    {"name": nps_q['id'], "op": "EQ", "values": low_nps_ids},
                ]
            })
        if (low_sat_ids and high_nps_ids) or (high_sat_ids and low_nps_ids):
            rules_applied.append(f"⑤ 剔除满意度-NPS冲突（低满意+高推荐 / 高满意+低推荐）")
        else:
            rules_skipped.append("⑤ 满意度-NPS冲突：未能匹配到量表选项值")
    else:
        if not sat_q and not nps_q:
            rules_skipped.append("⑤ 满意度-NPS冲突：未找到满意度题和NPS题（跳过）")
        elif not sat_q:
            rules_skipped.append("⑤ 满意度-NPS冲突：未找到满意度题（跳过）")
        elif not nps_q:
            rules_skipped.append("⑤ 满意度-NPS冲突：未找到NPS题（跳过）")
        else:
            rules_skipped.append("⑤ 满意度-NPS冲突：题目不是量表类型（跳过）")

    # ── 规则 ⑥：陷阱选项（门控追问题里的否定型互斥选项，仅按用户勾选应用）──
    trap_candidates = detect_trap_options(questions)
    if include_trap_indices:
        # 题号归一化：_q_index 数字题号返回 int、非数字原样返回 str；
        # _parse_traps 传入的是 int 集合。两边统一成 int（无法转则用 str）后再比对，避免类型不一致漏匹配。
        def _norm_idx(v):
            try:
                return int(v)
            except (TypeError, ValueError):
                return str(v)
        if include_trap_indices == "all":
            want = {_norm_idx(t["index"]) for t in trap_candidates}
        else:
            want = {_norm_idx(x) for x in include_trap_indices}
        for t in trap_candidates:
            if _norm_idx(t["index"]) in want:
                conditions.append({
                    "and": [{"name": t["question_id"], "op": "EQ", "values": [t["option_id"]]}]
                })
                rules_applied.append(
                    f"⑥ 剔除陷阱选项：Q{t['index']}「{t['question_title']}」勾选了互斥项"
                    f"「{t['option_text']}」（该题仅在 {t['gated_by_summary']} 时才弹出）"
                )

    return {
        "conditions": conditions,
        "rules_applied": rules_applied,
        "rules_skipped": rules_skipped,
        "trap_candidates": trap_candidates,
    }


# ─── 核心类 ──────────────────────────────────────────────────────────────────

class SurveyDownloader:
    """网易问卷下载器（支持国内/国外双平台）"""

    def __init__(self, config_path=None, platform=None):
        self.config_path = config_path or CONFIG_FILE
        self.session = requests.Session()
        self.session.headers.update(DEFAULT_HEADERS)
        # 从 config 或参数确定平台
        self.platform = platform  # 可能为 None，后续从 config 加载
        self._load_config()
        # 如果 config 中没有平台信息且未指定，默认国内
        if not self.platform:
            self.platform = DEFAULT_PLATFORM
        pf = PLATFORMS[self.platform]
        self.base_url = pf["base_url"]
        self.domain = pf["domain"]
        # 动态设置 origin/referer（根据平台域名）
        self.session.headers.update({
            "origin": self.base_url,
            "referer": f"{self.base_url}/index.html",
        })
        _log(f"Platform: {pf['label']} ({self.base_url})")

    # ── Cookie 管理 ──────────────────────────────────────────────────────

    def _load_config(self):
        """从对应平台的 config 文件加载 Cookie（支持 config.json / config_global.json）"""
        # 优先用平台对应的 config 文件，找不到时回退通用 config.json
        pf_key = self.platform or DEFAULT_PLATFORM
        cfg_path = _config_file(pf_key)
        if not os.path.exists(cfg_path):
            cfg_path = self.config_path  # 回退
        if not os.path.exists(cfg_path):
            return False
        with open(cfg_path, "r", encoding="utf-8") as f:
            config = json.load(f)
        # 从 config 加载平台（如果未通过参数指定）
        if not self.platform and config.get("platform"):
            self.platform = config["platform"]
        # 确定 cookie domain 并加载所有 Cookie
        pf_key = self.platform or DEFAULT_PLATFORM
        domain = PLATFORMS.get(pf_key, PLATFORMS[DEFAULT_PLATFORM])["domain"]
        for name, value in config.get("cookies", {}).items():
            if value:  # 跳过空值
                self.session.cookies.set(name, value, domain=domain)
        return True

    def save_config(self, cookies_dict):
        """保存 Cookie 和平台信息到对应平台的 config 文件（保留已有的 web_access_browser 偏好）"""
        cfg_path = _config_file(self.platform or DEFAULT_PLATFORM)
        existing = {}
        if os.path.exists(cfg_path):
            try:
                with open(cfg_path, "r", encoding="utf-8") as f:
                    existing = json.load(f)
            except Exception:
                existing = {}
        config = {
            "platform": self.platform or DEFAULT_PLATFORM,
            "cookies": cookies_dict,
            "updated_at": datetime.now().isoformat(),
        }
        # 保留浏览器偏好（CDP 免登录用），避免每次刷新 cookie 后丢失
        if existing.get("web_access_browser"):
            config["web_access_browser"] = existing["web_access_browser"]
        with open(cfg_path, "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=2)
        _log(f"Config saved to {cfg_path}")

    def _read_config_raw(self):
        """读取当前平台 config 文件原始 dict（不存在返回 {}）"""
        cfg_path = _config_file(self.platform or DEFAULT_PLATFORM)
        if not os.path.exists(cfg_path):
            return {}
        try:
            with open(cfg_path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}

    def _get_browser_pref(self):
        """已持久化的日常浏览器偏好（用于 CDP 免登录抓 cookie）"""
        return self._read_config_raw().get("web_access_browser")

    def _save_browser_pref(self, browser):
        """把日常浏览器偏好写入 config（合并保留 cookies 等已有字段）"""
        cfg_path = _config_file(self.platform or DEFAULT_PLATFORM)
        config = self._read_config_raw()
        config["web_access_browser"] = browser
        config.setdefault("platform", self.platform or DEFAULT_PLATFORM)
        with open(cfg_path, "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=2)
        _log(f"Saved browser preference '{browser}' to {cfg_path}")

    # ── 自动刷新 Cookie ──────────────────────────────────────────────────

    def _run_grab_cookie(self, browser=None, list_only=False, timeout=30):
        """
        调用内嵌的 webaccess/grab_cookie.mjs（Node），从用户日常浏览器 CDP 抓 cookie。
        返回解析后的 dict（含 status），或 {"status": "unavailable", "reason": ...}
        表示 CDP 路径整体不可用（应回退 Playwright）。
        """
        import shutil
        node = shutil.which("node")
        if not node:
            return {"status": "unavailable", "reason": "node_not_found"}
        script = os.path.join(_SCRIPT_DIR, "webaccess", "grab_cookie.mjs")
        if not os.path.exists(script):
            return {"status": "unavailable", "reason": "script_missing"}

        cmd = [node, script, "--platform", self.platform or DEFAULT_PLATFORM]
        if list_only:
            cmd.append("--list")
        elif browser:
            cmd += ["--browser", browser]

        import subprocess
        try:
            r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", timeout=timeout)
        except subprocess.TimeoutExpired:
            return {"status": "unavailable", "reason": "cdp_timeout"}
        except Exception as e:
            return {"status": "unavailable", "reason": f"spawn_error: {e}"}

        out = (r.stdout or "").strip()
        if not out:
            return {"status": "unavailable", "reason": "empty_output", "stderr": (r.stderr or "").strip()[:200]}
        try:
            return json.loads(out)
        except Exception:
            return {"status": "unavailable", "reason": "bad_json", "raw": out[:200]}

    def grab_cookie_via_cdp(self, browser=None, save_pref=False):
        """
        显式入口（供 CLI cookie-cdp 使用）：从日常浏览器抓 cookie 并落地 config。
        返回原始 status dict；status=ok 时已写入 config，可选持久化浏览器偏好。
        """
        result = self._run_grab_cookie(browser=browser)
        if result.get("status") == "ok":
            self.save_config(result.get("cookies", {}))
            self._load_config()
            picked_browser = (result.get("browser") or {}).get("id")
            if save_pref and picked_browser and picked_browser != "fallback":
                self._save_browser_pref(picked_browser)
        return result

    def _try_cdp_refresh(self):
        """中途自动刷新时优先尝试 CDP（非阻塞）：成功返回 True，否则 False（交给 Playwright 兜底）"""
        pref = self._get_browser_pref()
        result = self._run_grab_cookie(browser=pref)
        status = result.get("status")
        if status == "ok":
            self.save_config(result.get("cookies", {}))
            self._load_config()
            _log(f"CDP cookie 刷新成功（浏览器: {(result.get('browser') or {}).get('label')}）")
            return True
        # 多浏览器且无偏好 → 中途无法弹窗，本次回退；提示可先做一次性设置
        if status == "ambiguous":
            ids = [b.get("id") for b in result.get("browsers", [])]
            _log(f"CDP：检测到多个浏览器 {ids}，无法在运行中途选择，本次回退 Playwright。"
                 f"可先运行 `cookie-cdp --browser <id> --save-pref` 设置以启用免登录。")
        elif status == "no_login":
            _log("CDP：浏览器已连接但未登录问卷平台，回退 Playwright。")
        elif status in ("empty",):
            _log("CDP：未检测到开启远程调试的浏览器，回退 Playwright。")
        elif status == "unavailable":
            _log(f"CDP 不可用（{result.get('reason')}），回退 Playwright。")
        else:
            _log(f"CDP 刷新未成功（{status}），回退 Playwright。")
        return False

    def _auto_refresh_cookie(self):
        """
        自动刷新 Cookie：优先走 CDP（复用日常浏览器登录态，免独立 profile / 免首次手动登录），
        失败则回退到原有 refresh_cookie.py（Playwright）流程。刷新后重新加载 config。
        """
        # 1. 优先尝试 CDP（非阻塞，任何问题都回退）
        try:
            if self._try_cdp_refresh():
                return True
        except Exception as e:
            _log(f"CDP 刷新异常，回退 Playwright：{e}")

        # 2. 回退：原有 Playwright 流程（保持不变）
        refresh_script = os.path.join(
            os.path.dirname(os.path.abspath(__file__)), "refresh_cookie.py"
        )
        if not os.path.exists(refresh_script):
            _log("refresh_cookie.py not found, cannot auto-refresh.")
            return False

        import subprocess
        python_exe = sys.executable
        cmd = [python_exe, refresh_script, "--timeout", "300", "--platform", self.platform or DEFAULT_PLATFORM]
        # 复用已保存的浏览器偏好（CDP 抓取时记录的日常浏览器），让 Playwright 也优先用同一款
        pref = self._get_browser_pref()
        if pref:
            cmd += ["--browser", pref]
        _log(f"Running refresh_cookie.py (platform={self.platform}, browser={pref or 'auto'})...")
        try:
            result = subprocess.run(
                cmd,
                capture_output=False,
                timeout=310,
            )
            if result.returncode == 0:
                # 重新加载 config
                self._load_config()
                return True
            else:
                _log("refresh_cookie.py exited with error.")
                return False
        except subprocess.TimeoutExpired:
            _log("refresh_cookie.py timed out.")
            return False
        except Exception as e:
            _log(f"Failed to run refresh_cookie.py: {e}")
            return False

    # ── 认证检查 ─────────────────────────────────────────────────────────

    def check_auth(self):
        """检查 Cookie 是否有效（尝试拉取问卷列表）"""
        try:
            resp = self.session.post(
                f"{self.base_url}{API_SURVEY_LIST}",
                json={
                    "pageNo": 1, "surveyName": "", "status": "-1",
                    "deliveryRange": -1, "type": -1, "groupId": -1,
                    "groupUser": -1, "gameName": "",
                },
            )
            data = resp.json()
            return data.get("resultCode") == 100
        except Exception as e:
            _log(f"Auth check failed: {e}")
            return False

    # ── 问卷搜索 ─────────────────────────────────────────────────────────

    def search_surveys(self, name="", page=1):
        """按名称搜索问卷列表"""
        resp = self.session.post(
            f"{self.base_url}{API_SURVEY_LIST}",
            json={
                "pageNo": page,
                "surveyName": name,
                "status": "-1",
                "deliveryRange": -1,
                "type": -1,
                "groupId": -1,
                "groupUser": -1,
                "gameName": "",
            },
        )
        data = resp.json()
        if data.get("resultCode") != 100:
            return {"status": "error", "message": data.get("resultDesc", "Unknown error")}

        surveys = data.get("dataList", [])
        # status 字段含义: 0=未发布, 1=回收中, 2=已停止回收, 3=已关闭
        _STATUS_MAP = {0: "未发布", 1: "回收中", 2: "已停止", 3: "已关闭"}
        results = []
        for s in surveys:
            raw_status = s.get("status", -1)
            results.append({
                "id": s.get("id"),
                "name": s.get("surveyName", ""),
                "status": raw_status,
                "statusLabel": _STATUS_MAP.get(raw_status, f"未知({raw_status})"),
                "responses": s.get("recycleCount", 0),
                "createTime": s.get("createTime", ""),
            })

        page_info = data.get("page") or {}
        total = page_info.get("totalCount", len(results))

        return {"status": "success", "surveys": results, "total": total}

    # ── 获取题目列表 ─────────────────────────────────────────────────────

    def get_question_list(self, survey_id):
        """获取问卷的题目列表（用于构建导出请求）"""
        resp = self.session.post(
            f"{self.base_url}{API_QUESTION_LIST}",
            json={"surveyId": survey_id, "type": "", "keyWord": "", "questionExportList": []},
        )
        data = resp.json()
        if data.get("resultCode") != 100:
            _log(f"get_question_list failed: {data.get('resultDesc')}")
            return None
        # 题目列表在 data.questionExportList 中
        inner = data.get("data")
        if isinstance(inner, dict):
            return inner.get("questionExportList") or []
        return inner or data.get("dataList") or []

    # ── 获取问卷详情（含选项）────────────────────────────────────────────

    def get_question_detail(self, survey_id):
        """获取问卷完整题目结构（含选项 ID 和文本），用于清洗条件构建"""
        resp = self.session.get(
            f"{self.base_url}{API_QUESTION_DETAIL}",
            params={"surveyId": survey_id, "from": "dataclean"},
        )
        data = resp.json()
        if data.get("resultCode") != 100:
            _log(f"get_question_detail failed: {data.get('resultDesc')}")
            return None
        return data.get("dataList") or data.get("data") or []

    # ── 数据清洗 ─────────────────────────────────────────────────────────

    def set_clean_conditions(self, survey_id, conditions, enabled=1):
        """设置问卷的数据清洗条件"""
        body = {
            "surveyId": survey_id,
            "enabled": enabled,
            "conditions": conditions,
        }
        resp = self.session.post(f"{self.base_url}{API_SET_DC_CONDITION}", json=body)
        return resp.json()

    def get_clean_conditions(self, survey_id):
        """获取问卷当前的数据清洗条件"""
        resp = self.session.get(
            f"{self.base_url}{API_GET_DC_CONDITION}",
            params={"surveyId": survey_id},
        )
        return resp.json()

    def auto_clean(self, survey_id, dry_run=False, trap_indices=None):
        """
        自动清洗：识别问卷结构 → 构建清洗规则 → (可选)提交到服务端
        dry_run: 仅预览规则，不实际提交
        trap_indices: 需一并剔除的陷阱题题号集合，或 "all"；None 表示不应用陷阱条件
        返回: {"status": "success/preview/error", "rules_applied": [...], ...}
        """
        # 1. 获取问卷完整题目结构
        questions = self.get_question_detail(survey_id)
        if questions is None:
            return {"status": "error", "message": "Failed to get question detail"}

        _log(f"Loaded {len(questions)} questions for cleaning analysis")

        # 2. 自动构建清洗条件
        result = build_clean_conditions(questions, include_trap_indices=trap_indices)
        conditions = result["conditions"]
        trap_candidates = result.get("trap_candidates", [])

        _log(f"Built {len(conditions)} cleaning conditions")
        for r in result["rules_applied"]:
            _log(f"  ✓ {r}")
        for r in result["rules_skipped"]:
            _log(f"  ⊘ {r}")
        if trap_candidates:
            _log(f"Detected {len(trap_candidates)} trap option(s) (opt-in):")
            for t in trap_candidates:
                _log(f"  ⚠ Q{t['index']} 「{t['option_text']}」(gated by {t['gated_by_summary']})")

        # 3. 如果是预览模式，返回规则不提交
        if dry_run:
            current = _read_cleaning(self, survey_id, questions)
            previous = current['conditions']
            changes = None if previous is None else {
                'added': [rule for rule in conditions if rule not in previous],
                'removed': [rule for rule in previous if rule not in conditions],
                'added_rules': _describe_clean_rules([rule for rule in conditions if rule not in previous], questions),
                'removed_rules': _describe_clean_rules([rule for rule in previous if rule not in conditions], questions),
            }
            return {
                "status": "preview",
                "current_cleaning": current,
                "rule_changes": changes,
                "message": f"预览：将应用 {len(conditions)} 条清洗规则（未提交）",
                "survey_id": survey_id,
                "total_conditions": len(conditions),
                "rules_applied": result["rules_applied"],
                "rules_skipped": result["rules_skipped"],
                "trap_candidates": trap_candidates,
            }

        from clean_snapshot import snapshot
        backup_dir = os.path.join(_SCRIPT_DIR, '.clean_snapshots')
        backup_path = os.path.join(backup_dir, f'{self.platform}_{survey_id}_{datetime.now():%Y%m%d%H%M%S%f}.json')
        try:
            os.makedirs(backup_dir, exist_ok=True)
            snapshot(self, survey_id, backup_path)
        except (OSError, ValueError, AttributeError, TypeError) as exc:
            return {'status': 'error', 'message': f'清洗配置备份失败，未提交：{type(exc).__name__}'}
        try:
            resp = self.set_clean_conditions(survey_id, conditions, enabled=1)
        except (requests.RequestException, ValueError):
            return {'status': 'error', 'message': '提交结果无法确认，请检查系统配置，不要重复提交', 'backup': backup_path}
        if not isinstance(resp, dict) or resp.get("resultCode") != 100:
            return {
                "status": "error",
                "message": f"设置清洗规则失败：{resp.get('resultDesc', '未知错误') if isinstance(resp, dict) else '无效响应'}",
                "backup": backup_path,
                "rules_applied": result["rules_applied"],
                "rules_skipped": result["rules_skipped"],
            }

        actual = _read_cleaning(self, survey_id, questions)
        if not actual['enabled'] or (
            [_comparable_clean_rule(rule) for rule in actual['conditions']]
            != [_comparable_clean_rule(rule) for rule in conditions]
        ):
            return {'status': 'error', 'message': '清洗提交后回读不一致或无法核实，已停止；请检查系统配置，不要重复提交',
                    'backup': backup_path, 'cleaning': actual}
        return {
            "status": "success",
            "backup": backup_path,
            "cleaning": actual,
            "message": f"已配置并核验 {len(conditions)} 条清洗规则",
            "survey_id": survey_id,
            "total_conditions": len(conditions),
            "rules_applied": result["rules_applied"],
            "rules_skipped": result["rules_skipped"],
            "trap_candidates": trap_candidates,
        }

    # ── 获取问卷创建时间 ─────────────────────────────────────────────────

    def get_create_time(self, survey_id):
        """
        获取问卷的数据时间范围（用于导出的起止时间）。
        API 返回 {"begin": 毫秒时间戳, "end": 毫秒时间戳, ...}
        返回: (begin_ts, end_ts) 元组，或 None
        """
        try:
            resp = self.session.get(
                f"{self.base_url}{API_CREATE_TIME}",
                params={"surveyId": survey_id},
            )
            data = resp.json()
            if data.get("resultCode") == 100 and data.get("data"):
                inner = data["data"]
                if isinstance(inner, dict):
                    begin = inner.get("begin") or inner.get("selectBegin")
                    end = inner.get("end") or inner.get("selectEnd")
                    if begin and end:
                        return (int(begin), int(end))
                # 兼容：如果返回的是单个时间戳
                if isinstance(inner, (int, float)):
                    return (int(inner), None)
        except Exception as e:
            _log(f"get_create_time failed: {e}")
        return None

    # ── 触发导出 ─────────────────────────────────────────────────────────

    def trigger_export(self, survey_id, data_type, begin, end, questions):
        """
        触发数据导出
        data_type: 0=文本数据, 1=量化数据
        begin/end: 毫秒时间戳
        questions: 题目列表（带 selected=1）
        """
        body = {
            "surveyId": survey_id,
            "begin": begin,
            "end": end,
            "dimen": DEFAULT_DIMEN,
            "dataType": data_type,
            "questionExportList": questions,
        }
        resp = self.session.post(f"{self.base_url}{API_EXPORT_PAPERS}", json=body)
        data = resp.json()
        if data.get("resultCode") != 100:
            _log(f"trigger_export(type={data_type}) failed: {data.get('resultDesc')}")
        return data

    # ── 查询导出状态 ─────────────────────────────────────────────────────

    def check_export_status(self, survey_id):
        """查询导出进度"""
        resp = self.session.get(
            f"{self.base_url}{API_EXPORT_STATUS}",
            params={"surveyId": survey_id},
        )
        return resp.json()

    def wait_for_export(self, survey_id, target_types, timeout=300, poll_interval=3):
        """
        轮询等待导出完成
        target_types: 需要等待的 type 集合，如 {0, 1}
        返回: {"status": "success", "exports": [...]} 或 {"status": "error", ...}
        """
        start_time = time.time()
        while time.time() - start_time < timeout:
            status_data = self.check_export_status(survey_id)
            if status_data.get("resultCode") != 100:
                return {"status": "error", "message": "Failed to check export status"}

            data_list = status_data.get("dataList", [])
            if data_list:
                # 只检查我们需要的 type
                relevant = [item for item in data_list if item.get("type") in target_types]
                if len(relevant) >= len(target_types):
                    all_done = all(item.get("status") == 1 for item in relevant)
                    if all_done:
                        return {"status": "success", "exports": relevant}

            elapsed = int(time.time() - start_time)
            _log(f"Waiting for export... ({elapsed}s)")
            time.sleep(poll_interval)

        return {"status": "error", "message": f"Export timeout after {timeout}s"}

    # ── 下载文件 ─────────────────────────────────────────────────────────

    def download_file(self, survey_id, data_type, output_dir, begin_ts=None, end_ts=None, survey_name=None):
        """
        下载已导出的文件
        data_type: 0=文本数据, 1=量化数据
        begin_ts/end_ts: 毫秒时间戳，用于文件名中的数据周期
        survey_name: 问卷名称，用于文件名（可选）
        返回: 下载后的文件绝对路径，失败返回 None
        """
        url = f"{self.base_url}{API_DOWNLOAD}"
        resp = self.session.get(
            url,
            params={"surveyId": survey_id, "type": data_type},
            stream=True,
        )

        if resp.status_code != 200:
            _log(f"Download failed: HTTP {resp.status_code}")
            return None

        # 从 Content-Disposition 解析原始文件扩展名
        content_disp = resp.headers.get("content-disposition", "")
        orig_filename = None
        if "filename" in content_disp:
            match = re.search(r"filename\*=UTF-8''(.+?)(?:;|$)", content_disp)
            if match:
                orig_filename = unquote(match.group(1).strip('"'))
            else:
                match = re.search(r'filename="?([^";]+)"?', content_disp)
                if match:
                    orig_filename = unquote(match.group(1).strip())

        # 确定扩展名
        # dataType: 0=文本数据(xlsx), 1=量化数据(csv)
        if orig_filename:
            ext = os.path.splitext(orig_filename)[1]  # 如 .csv 或 .xlsx
        else:
            ext = ".xlsx" if data_type == 0 else ".csv"

        # 构建文件名：survey_{id}_{问卷名}【文本数据/量化数据】{起始日期}-{结束日期}{ext}
        type_label = "文本数据" if data_type == 0 else "量化数据"
        safe = _safe_name(survey_name)
        name_part = f"_{safe}" if safe else ""
        if begin_ts and end_ts:
            begin_str = datetime.fromtimestamp(begin_ts / 1000).strftime("%Y%m%d")
            end_str = datetime.fromtimestamp(end_ts / 1000).strftime("%Y%m%d")
            date_range = f"{begin_str}-{end_str}"
        else:
            date_range = "all"
        filename = f"survey_{survey_id}{name_part}【{type_label}】{date_range}{ext}"

        filepath = os.path.join(output_dir, filename)
        with open(filepath, "wb") as f:
            for chunk in resp.iter_content(chunk_size=8192):
                f.write(chunk)

        file_size = os.path.getsize(filepath)
        _log(f"Downloaded: {filepath} ({file_size:,} bytes)")

        # 检测是否为 ZIP 压缩包（服务端大文件会自动压缩为 ZIP 内含多个 CSV/XLSX 分片）
        # 注意：XLSX 本身也是 ZIP 格式，需要区分"真正的分片 ZIP"和"正常的 XLSX"
        import zipfile
        is_data_zip = False
        if zipfile.is_zipfile(filepath):
            with zipfile.ZipFile(filepath, 'r') as zf:
                member_names = zf.namelist()
                # 如果 ZIP 里包含 .csv 或 .xlsx 文件，说明是服务端分片压缩包
                data_files = [n for n in member_names if n.lower().endswith(('.csv', '.xlsx'))]
                is_data_zip = len(data_files) > 0
                if not is_data_zip:
                    _log(f"File is a valid XLSX (ZIP with {len(member_names)} Office XML parts), keeping as-is")

        if is_data_zip:
            _log(f"Detected data ZIP archive ({len(data_files)} data files), extracting...")
            extract_dir = output_dir
            # 创建 _raw/ 子目录保留原始 ZIP 与分片，避免合并/删除后用户无法回溯
            raw_dir = os.path.join(output_dir, "_raw")
            os.makedirs(raw_dir, exist_ok=True)
            try:
                import shutil as _shutil
                raw_zip_path = os.path.join(raw_dir, os.path.basename(filepath))
                _shutil.copy2(filepath, raw_zip_path)
                _log(f"Preserved raw ZIP: {raw_zip_path}")
            except Exception as e:
                _log(f"WARNING: Failed to preserve raw ZIP: {e}")

            extracted_files = []
            with zipfile.ZipFile(filepath, 'r') as zf:
                for member in zf.namelist():
                    # 解压并重命名为统一格式
                    zf.extract(member, extract_dir)
                    src = os.path.join(extract_dir, member)
                    member_ext = os.path.splitext(member)[1]
                    dest_name = f"survey_{survey_id}{name_part}【{type_label}】{date_range}{member_ext}"
                    dest = os.path.join(extract_dir, dest_name)
                    # 如果目标文件已存在，添加序号避免冲突
                    counter = 1
                    while os.path.exists(dest) and dest != src:
                        dest_name = f"survey_{survey_id}{name_part}【{type_label}】{date_range}_{counter}{member_ext}"
                        dest = os.path.join(extract_dir, dest_name)
                        counter += 1
                    if src != dest:
                        os.rename(src, dest)
                    extracted_files.append(dest)
                    _log(f"Extracted: {dest} ({os.path.getsize(dest):,} bytes)")
            # 删除原始 ZIP 文件（_raw/ 中已有副本）
            os.remove(filepath)
            # 清理 ZIP 解压可能产生的空目录
            for member in zf.namelist():
                member_dir = os.path.join(output_dir, os.path.dirname(member))
                if os.path.isdir(member_dir) and not os.listdir(member_dir):
                    try:
                        os.rmdir(member_dir)
                    except OSError:
                        pass

            # 合并前先把所有分片复制到 _raw/，因为合并函数内部会删除分片
            try:
                import shutil as _shutil
                for f in extracted_files:
                    _shutil.copy2(f, os.path.join(raw_dir, os.path.basename(f)))
                _log(f"Preserved {len(extracted_files)} raw shard(s) under: {raw_dir}")
            except Exception as e:
                _log(f"WARNING: Failed to preserve raw shards: {e}")

            # 如果有多个分片文件，自动合并
            if len(extracted_files) > 1:
                merged_name = f"survey_{survey_id}{name_part}【{type_label}】{date_range}"
                # 按扩展名分组
                csv_files = sorted([f for f in extracted_files if f.endswith('.csv')])
                xlsx_files = sorted([f for f in extracted_files if f.endswith('.xlsx')])

                if csv_files:
                    merged_path = os.path.join(output_dir, merged_name + ".csv")
                    result = _merge_csv_files(csv_files, merged_path)
                    if result:
                        filepath = result
                    else:
                        filepath = csv_files[0]
                elif xlsx_files:
                    merged_path = os.path.join(output_dir, merged_name + ".xlsx")
                    result = _merge_xlsx_files(xlsx_files, merged_path)
                    if result:
                        filepath = result
                    else:
                        filepath = xlsx_files[0]
                else:
                    filepath = extracted_files[0]
            else:
                filepath = extracted_files[0] if extracted_files else filepath

        if not is_data_zip and filepath.lower().endswith('.csv'):
            import shutil
            raw_dir = os.path.join(output_dir, '_raw')
            os.makedirs(raw_dir, exist_ok=True)
            shutil.copy2(filepath, os.path.join(raw_dir, os.path.basename(filepath)))
            filepath = _merge_csv_files([filepath], filepath)

        return filepath

    # ── 下载统计报表 ──────────────────────────────────────────────────────

    def download_stat_report(self, survey_id, output_dir, begin_ts=None, end_ts=None, survey_name=None):
        """
        从问卷系统直接下载基础统计报表（各题频率汇总 xlsx）。
        调用 /view/survey_stat/download_questions_stat
        begin_ts/end_ts: 毫秒时间戳
        返回: 下载后的文件绝对路径，失败返回 None
        """
        if not begin_ts or not end_ts:
            _log("download_stat_report: begin_ts/end_ts required, skipping")
            return None

        url = f"{self.base_url}/view/survey_stat/download_questions_stat"
        resp = self.session.get(
            url,
            params={"surveyId": survey_id, "begin": begin_ts, "end": end_ts},
            stream=True,
        )

        if resp.status_code != 200:
            _log(f"Stat report download failed: HTTP {resp.status_code}")
            return None

        # 检查是否返回 JSON 错误（而非文件）
        ct = resp.headers.get("content-type", "")
        if "json" in ct:
            try:
                err = resp.json()
                _log(f"Stat report API error: {err.get('resultDesc', err)}")
            except Exception:
                pass
            return None

        safe = _safe_name(survey_name)
        name_part = f"_{safe}" if safe else ""
        if begin_ts and end_ts:
            begin_str = datetime.fromtimestamp(begin_ts / 1000).strftime("%Y%m%d")
            end_str = datetime.fromtimestamp(end_ts / 1000).strftime("%Y%m%d")
            date_range = f"_{begin_str}-{end_str}"
        else:
            date_range = ""
        filename = f"survey_{survey_id}{name_part}_基础统计{date_range}.xlsx"
        filepath = os.path.join(output_dir, filename)

        try:
            with open(filepath, "wb") as f:
                for chunk in resp.iter_content(chunk_size=8192):
                    f.write(chunk)
        except PermissionError:
            _log(f"WARNING: 统计报表写入被拒绝（文件可能正被 Excel 打开）：{filepath}。"
                 f"跳过统计报表，原始数据不受影响。")
            return None

        file_size = os.path.getsize(filepath)
        _log(f"Downloaded stat report: {filepath} ({file_size:,} bytes)")
        return filepath

    # ── 主流程 ───────────────────────────────────────────────────────────

    def run(self, survey_id=None, survey_name=None, export_type="both",
            start_date=None, end_date=None, output_dir=None, select_index=None,
            clean=False, skip_existing=False, download_stat=True, trap_indices=None,
            export_timeout=300):
        """
        主入口：搜索问卷 → (可选)自动清洗 → 触发导出 → 等待完成 → 下载文件
        export_type: "both" | "text" | "quantified"
        clean: 是否在导出前自动配置清洗条件
        download_stat: 是否同时下载系统统计报表（默认 True）
        """
        # 1. 检查认证（失败时自动刷新 Cookie）
        if not self.check_auth():
            _log("Auth failed, attempting auto-refresh...")
            if self._auto_refresh_cookie():
                _log("Cookie refreshed, retrying auth...")
                if not self.check_auth():
                    return {
                        "status": "error",
                        "message": "Authentication failed even after cookie refresh.",
                    }
            else:
                return {
                    "status": "error",
                    "message": "Authentication failed and auto-refresh unavailable.",
                }

        # 2. 定位问卷
        target_id = None
        target_name = None

        if survey_id:
            target_id = int(survey_id)
            # 尝试获取问卷名称（非必须）
            search_result = self.search_surveys()
            for s in search_result.get("surveys", []):
                if s["id"] == target_id:
                    target_name = s["name"]
                    break
            if not target_name:
                target_name = f"Survey {target_id}"

        elif survey_name:
            search_result = self.search_surveys(survey_name)
            if search_result["status"] != "success":
                return search_result

            surveys = search_result["surveys"]
            if len(surveys) == 0:
                return {
                    "status": "no_match",
                    "message": f"No survey found matching '{survey_name}'",
                }
            elif len(surveys) == 1:
                target_id = surveys[0]["id"]
                target_name = surveys[0]["name"]
            else:
                # 多个匹配
                if select_index is not None:
                    idx = int(select_index)
                    if 0 <= idx < len(surveys):
                        target_id = surveys[idx]["id"]
                        target_name = surveys[idx]["name"]
                    else:
                        return {
                            "status": "error",
                            "message": f"Invalid selection: {idx}. Valid range: 0-{len(surveys)-1}",
                        }
                else:
                    return {
                        "status": "multiple_matches",
                        "message": f"Found {len(surveys)} surveys matching '{survey_name}':",
                        "matches": surveys,
                    }
        else:
            return {"status": "error", "message": "Please provide --id or --name"}

        _log(f"Target survey: [{target_id}] {target_name}")

        # 2.5 检查问卷状态：未发布(status=0)的问卷没有统计分析功能
        # 查找该问卷的 status（搜索结果中或重新搜索获取）
        survey_status = None
        survey_responses = 0
        check_result = self.search_surveys()
        if check_result.get("status") == "success":
            for s in check_result.get("surveys", []):
                if s["id"] == target_id:
                    survey_status = s.get("status")
                    survey_responses = s.get("responses", 0)
                    break

        if survey_status == 0:
            return {
                "status": "not_collecting",
                "message": f"问卷「{target_name}」(ID:{target_id}) 尚未发布或未开始回收，没有统计分析功能，无法导出数据。请先在问卷系统中发布并回收数据后再试。",
                "survey_id": target_id,
                "survey_name": target_name,
            }

        if survey_responses == 0 and survey_status is not None:
            _log(f"WARNING: Survey has 0 responses (status={survey_status})")

        # 2.6 自动清洗（如果启用）
        clean_result = None
        if clean:
            _log("Running auto-clean...")
            clean_result = self.auto_clean(target_id, trap_indices=trap_indices)
            if clean_result["status"] == "success":
                _log(f"Auto-clean done: {clean_result['message']}")
            else:
                _log(f"Auto-clean failed: {clean_result.get('message')}")
                return {"status": "error", "message": "清洗失败，已停止导出", "clean": clean_result}

        # 3. 获取题目列表
        questions = self.get_question_list(target_id)
        if questions is None:
            return {"status": "error", "message": "Failed to get question list"}

        # 标记全部题目为选中
        for q in questions:
            q["selected"] = 1
            if q.get("subQuestions"):
                for sq in q["subQuestions"]:
                    sq["selected"] = 1

        _log(f"Question count: {len(questions)}")

        # 4. 确定时间范围
        # 获取服务端记录的数据时间范围
        time_range = self.get_create_time(target_id)

        if start_date:
            begin_ts = int(datetime.strptime(start_date, "%Y-%m-%d").timestamp() * 1000)
        elif time_range and isinstance(time_range, tuple):
            begin_ts = time_range[0]
        else:
            begin_ts = int((datetime.now() - timedelta(days=730)).timestamp() * 1000)

        if end_date:
            end_ts = int((datetime.strptime(end_date, "%Y-%m-%d") + timedelta(days=1)).timestamp() * 1000) - 1
        elif time_range and isinstance(time_range, tuple) and time_range[1]:
            end_ts = time_range[1]
        else:
            end_ts = int(datetime.now().timestamp() * 1000)

        _log(f"Time range: {datetime.fromtimestamp(begin_ts/1000)} ~ {datetime.fromtimestamp(end_ts/1000)}")

        # 5. 确定导出类型
        # 网易问卷 API：dataType=0 是文本数据(xlsx)，dataType=1 是量化数据(csv)
        types_to_export = []
        if export_type in ("both", "text"):
            types_to_export.append((0, "text"))
        if export_type in ("both", "quantified"):
            types_to_export.append((1, "quantified"))

        # 5.5 skip-existing: 检查输出目录中是否已有同问卷同类型的数据文件
        output_warning = None
        if not output_dir:
            desktop = _desktop_directory()
            if os.path.isdir(desktop):
                output_dir = os.path.join(desktop, f'{_safe_name(target_name) or "survey"}_{target_id}')
            else:
                output_dir = os.getcwd()
                output_warning = '未找到桌面，已使用当前工作目录。'
        output_dir = os.path.abspath(output_dir)
        os.makedirs(output_dir, exist_ok=True)

        # 写入「进行中」状态，供调用方在终端超时截断时读取判断进度
        _write_status(output_dir, {
            "status": "running",
            "survey_id": target_id,
            "survey_name": target_name,
            "message": "下载中：正在触发导出 / 等待服务端 / 下载合并，请稍候…",
        })

        from download_manifest import fingerprint, record_download, reusable
        cleaning = (clean_result or {}).get('cleaning') or _read_cleaning(self, target_id)
        if not clean and any('字段 ' in rule for rule in cleaning['rules']):
            try:
                detail = self.get_question_detail(target_id) or []
            except (requests.RequestException, ValueError):
                detail = []
            cleaning['rules'] = _describe_clean_rules(cleaning['conditions'], detail)
        delivery = {'output_dir': output_dir, 'cleaning': cleaning}
        if output_warning:
            delivery['output_warning'] = output_warning
        cache_context = None
        if cleaning['status'] != 'unknown':
            cache_context = {'platform': self.platform, 'survey_id': target_id,
                             'begin': begin_ts, 'end': end_ts,
                             'cleaning': fingerprint({'enabled': cleaning['enabled'], 'conditions': cleaning['conditions']}),
                             'responses': survey_responses,
                             'questions': fingerprint(questions)}
        files = {}
        types_need_download = []
        if skip_existing and cache_context is not None:
            safe = _safe_name(target_name)
            for dt, dt_name in types_to_export:
                type_label = "文本数据" if dt == 0 else "量化数据"
                # 匹配 survey_{id}*【类型】*.csv/.xlsx（兼容新旧命名）
                existing = [
                    f for f in os.listdir(output_dir)
                    if f"survey_{target_id}" in f and f"【{type_label}】" in f
                    and (f.endswith('.csv') or f.endswith('.xlsx'))
                    and reusable(os.path.join(output_dir, f), dict(cache_context, data_type=dt))
                ]
                if existing:
                    # 取最新的文件（按修改时间排序）
                    existing.sort(key=lambda f: os.path.getmtime(os.path.join(output_dir, f)), reverse=True)
                    found = os.path.join(output_dir, existing[0])
                    _log(f"Skip download: found existing {dt_name} file → {existing[0]} ({os.path.getsize(found):,} bytes)")
                    files[f"{dt_name}_data"] = os.path.abspath(found)
                else:
                    types_need_download.append((dt, dt_name))
        else:
            types_need_download = list(types_to_export)

        # 如果所有原始数据文件都已存在，直接返回（统计报表仍按需下载）
        if not types_need_download:
            _log("All requested files already exist, skipping download entirely")
            if download_stat:
                _log("Downloading system stat report...")
                stat_path = self.download_stat_report(
                    target_id, output_dir, begin_ts, end_ts, survey_name=target_name
                )
                files["stat_data"] = os.path.abspath(stat_path) if stat_path else None
            missing = [key for key, path in files.items() if not path]
            result = {
                "status": "partial_success" if missing else "success",
                "survey_name": target_name,
                "survey_id": target_id,
                "files": files,
                "missing_files": missing,
                **delivery,
                "skipped": True,
            }
            if clean_result:
                result["clean"] = clean_result
            _write_status(output_dir, result)
            return result

        # 6. 触发导出（仅针对需要下载的类型）
        for dt, dt_name in types_need_download:
            _log(f"Triggering {dt_name} data export (dataType={dt})...")
            result = self.trigger_export(target_id, dt, begin_ts, end_ts, questions)
            if result.get("resultCode") != 100:
                result = {
                    "status": "error",
                    "message": f"Failed to trigger {dt_name} export: {result.get('resultDesc', 'Unknown')}",
                    **delivery,
                }
                _write_status(output_dir, result)
                return result
            _log(f"{dt_name} export triggered successfully")

        # 7. 等待导出完成
        target_type_set = {dt for dt, _ in types_need_download}
        _log("Waiting for export to complete...")
        wait_result = self.wait_for_export(target_id, target_type_set, timeout=export_timeout)
        if wait_result["status"] != "success":
            wait_result.update(delivery)
            _write_status(output_dir, wait_result)
            return wait_result

        _log("Export completed!")

        # 8. 下载文件
        for dt, dt_name in types_need_download:
            _log(f"Downloading {dt_name} data...")
            filepath = self.download_file(target_id, dt, output_dir, begin_ts, end_ts, survey_name=target_name)
            if filepath:
                files[f"{dt_name}_data"] = os.path.abspath(filepath)
                if cache_context is not None:
                    record_download(filepath, dict(cache_context, data_type=dt))
            else:
                files[f"{dt_name}_data"] = None
                _log(f"WARNING: Failed to download {dt_name} data")

        # 9. 下载系统统计报表（默认开启，可通过 download_stat=False 跳过）
        if download_stat:
            _log("Downloading system stat report...")
            stat_path = self.download_stat_report(
                target_id, output_dir, begin_ts, end_ts, survey_name=target_name
            )
            files["stat_data"] = os.path.abspath(stat_path) if stat_path else None
            if not stat_path:
                _log("WARNING: Failed to download stat report (non-fatal, raw data still available)")

        missing = [key for key, path in files.items() if not path]
        data_available = any(path for key, path in files.items() if key != 'stat_data')
        result = {
            "status": "error" if not data_available else "partial_success" if missing else "success",
            "survey_name": target_name,
            "survey_id": target_id,
            "files": files,
            "missing_files": missing,
            **delivery,
        }
        if clean_result:
            result["clean"] = clean_result
        _write_status(output_dir, result)
        return result


# ─── CLI ─────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="网易问卷数据自动下载工具（支持国内/国外双平台）",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "--platform", choices=["cn", "global"], default=None,
        help="平台: cn=国内(163.com), global=国外(easebar.com)。不指定时从 config.json 读取，默认 cn",
    )
    subparsers = parser.add_subparsers(dest="command", help="可用命令")

    # ── init: 初始化 Cookie ──────────────────────────────────────────────
    init_p = subparsers.add_parser("init", help="初始化 Cookie 配置")
    init_p.add_argument("--survey_token", required=False, default="", help="SURVEY_TOKEN cookie（国内必须，国外可选）")
    init_p.add_argument("--jsessionid", required=True, help="JSESSIONID cookie")
    init_p.add_argument("--p_info", default="", help="P_INFO cookie (optional)")

    # ── check: 检查认证 ─────────────────────────────────────────────────
    subparsers.add_parser("check", help="检查认证是否有效")

    # ── cookie-cdp: 从日常浏览器 CDP 抓 cookie（免独立 profile / 免首次手动登录）──
    cdp_p = subparsers.add_parser("cookie-cdp", help="从用户日常浏览器抓取登录 cookie（CDP）")
    cdp_p.add_argument("--browser", default=None, help="指定浏览器 id（chrome/edge/chromium 等）")
    cdp_p.add_argument("--save-pref", action="store_true", help="成功后把该浏览器记为偏好，后续自动使用")
    cdp_p.add_argument("--list", action="store_true", help="仅列出检测到的、已开启远程调试的浏览器")

    # ── search: 搜索问卷 ────────────────────────────────────────────────
    search_p = subparsers.add_parser("search", help="按名称搜索问卷")
    search_p.add_argument("--name", required=True, help="问卷名称（支持模糊搜索）")
    search_p.add_argument("--page", type=int, default=1, help="页码（默认 1）")

    # ── clean: 自动清洗 ─────────────────────────────────────────────────
    clean_p = subparsers.add_parser("clean", help="自动配置问卷数据清洗条件")
    clean_p.add_argument("--id", type=int, required=True, help="问卷 ID")
    clean_p.add_argument("--dry-run", action="store_true", help="仅预览规则，不实际提交")
    clean_p.add_argument("--traps", default=None,
                          help="一并剔除的陷阱题题号，逗号分隔（如 7,9,10,11）或 all；缺省不应用陷阱条件")

    # ── download: 下载数据 ──────────────────────────────────────────────
    dl_p = subparsers.add_parser("download", help="下载问卷数据")
    dl_p.add_argument("--id", type=int, help="问卷 ID")
    dl_p.add_argument("--name", help="问卷名称（模糊匹配）")
    dl_p.add_argument(
        "--type", choices=["both", "text", "quantified"], default="both",
        help="导出类型: both=两者, text=文本数据, quantified=量化数据（默认 both）",
    )
    dl_p.add_argument("--start", help="起始日期 (YYYY-MM-DD)")
    dl_p.add_argument("--end", help="结束日期 (YYYY-MM-DD)")
    dl_p.add_argument("--output_dir", help="输出目录（默认桌面下的问卷目录）")
    dl_p.add_argument("--select", type=int, help="多个匹配时的选择序号（从 0 开始）")
    dl_p.add_argument("--clean", action="store_true", help="下载前自动配置清洗条件")
    dl_p.add_argument("--skip-existing", action="store_true",
                       help="输出目录已有同问卷同类型文件时跳过下载，直接复用")
    dl_p.add_argument("--no-stat", action="store_true",
                       help="跳过下载系统统计报表（默认同时下载统计报表）")
    dl_p.add_argument("--traps", default=None,
                       help="一并剔除的陷阱题题号，逗号分隔（如 7,9,10,11）或 all；需配合 --clean")
    dl_p.add_argument("--export-timeout", type=int, default=300,
                       help="等待服务端导出完成的最长秒数（大问卷导出可能超过默认 300s，建议加大）")

    args = parser.parse_args()
    if not args.command:
        parser.print_help()
        return

    downloader = SurveyDownloader(platform=args.platform)

    # ── 执行命令 ─────────────────────────────────────────────────────────
    if args.command == "init":
        cookies = {"JSESSIONID": args.jsessionid}
        if args.survey_token:
            cookies["SURVEY_TOKEN"] = args.survey_token
        if args.p_info:
            cookies["P_INFO"] = args.p_info
        downloader.save_config(cookies)

        # 重新加载并验证
        downloader = SurveyDownloader()
        if downloader.check_auth():
            _json_output({"status": "success", "message": "Cookie 配置成功，认证验证通过 ✓"})
        else:
            _json_output({"status": "warning", "message": "Cookie 已保存，但认证验证失败。请检查 Cookie 是否正确。"})

    elif args.command == "cookie-cdp":
        if getattr(args, "list", False):
            _json_output(downloader._run_grab_cookie(list_only=True))
        else:
            result = downloader.grab_cookie_via_cdp(
                browser=args.browser, save_pref=args.save_pref
            )
            if result.get("status") == "ok":
                ok_auth = downloader.check_auth()
                result["auth_valid"] = ok_auth
            _json_output(result)

    elif args.command == "check":
        if downloader.check_auth():
            _json_output({"status": "success", "message": "认证有效 ✓"})
        else:
            _log("Auth invalid, attempting auto-refresh...")
            if downloader._auto_refresh_cookie() and downloader.check_auth():
                _json_output({"status": "success", "message": "认证已自动刷新 ✓"})
            else:
                _json_output({"status": "error", "message": "认证无效，自动刷新失败。请手动运行 init 命令。"})

    elif args.command == "search":
        # 搜索前先检查认证，失败时自动刷新
        if not downloader.check_auth():
            _log("Auth invalid for search, attempting auto-refresh...")
            if downloader._auto_refresh_cookie():
                downloader = SurveyDownloader(platform=args.platform)  # 重新加载
            else:
                _json_output({"status": "error", "message": "认证无效，自动刷新失败。请手动运行 init 命令。"})
                return
        result = downloader.search_surveys(args.name, args.page)
        _json_output(result)

    elif args.command == "clean":
        # 清洗前检查问卷状态
        pre_check = downloader.search_surveys()
        if pre_check.get("status") == "success":
            for s in pre_check.get("surveys", []):
                if s["id"] == args.id and s.get("status") == 0:
                    _json_output({
                        "status": "not_collecting",
                        "message": f"问卷 (ID:{args.id}) 尚未发布或未开始回收，无法配置清洗条件。",
                    })
                    return
        dry_run = getattr(args, 'dry_run', False)
        result = downloader.auto_clean(args.id, dry_run=dry_run, trap_indices=_parse_traps(args.traps))
        _json_output(result)

    elif args.command == "download":
        if args.traps and not args.clean:
            _log("WARNING: --traps 仅在配合 --clean 时生效，本次未加 --clean，已忽略陷阱题参数。")
        result = downloader.run(
            survey_id=args.id,
            survey_name=args.name,
            export_type=args.type,
            start_date=args.start,
            end_date=args.end,
            output_dir=args.output_dir,
            select_index=args.select,
            clean=args.clean,
            skip_existing=args.skip_existing,
            download_stat=not args.no_stat,
            trap_indices=_parse_traps(args.traps),
            export_timeout=args.export_timeout,
        )
        _json_output(result)


if __name__ == "__main__":
    main()
