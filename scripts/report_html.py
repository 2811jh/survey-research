import argparse
from decimal import Decimal, ROUND_HALF_UP
from html import escape
import json
import math
from pathlib import Path
import re


CSS = '''
:root{color:#24332f;background:#f3f6f5;font:15px/1.65 "Microsoft YaHei",sans-serif}
*{box-sizing:border-box}main{max-width:1440px;margin:auto;padding:24px clamp(12px,4vw,56px)}
h1,h2,h3,caption{color:#193a31}h1{font-size:26px}h2{border-bottom:2px solid #28745e;padding-bottom:6px}h3,caption{font-size:17px;font-weight:700}
nav{display:flex;gap:8px 18px;flex-wrap:wrap}nav a{color:#226651}.intro,figure,.table-block,.summary{background:white;padding:14px 18px;margin:14px 0;border:1px solid #dce5e1;border-radius:5px}
.note,figcaption,small{color:#596862;font-size:12px}.tkey{background:#edf5f1;border-left:3px solid #387b63;padding:8px 12px;margin-bottom:10px}.tkey ul{margin:4px 0;padding-left:22px}
.scroll{overflow:auto}table{width:100%;border-collapse:collapse;font-size:13px}caption{text-align:left;padding:0 0 6px}caption small{font-weight:400}th,td{border:1px solid #dce5e1;padding:4px 8px;text-align:center}thead th{background:#e8f1ee}tbody th{text-align:left;min-width:135px;font-weight:400}td,thead th{white-space:nowrap}.up{background:#d5eddf;color:#175236}.down{background:#fae2de;color:#852f28}
.bars{list-style:none;margin:0;padding:0;max-width:750px}.bars li{display:grid;grid-template-columns:minmax(0,2fr) minmax(40px,3fr) 4ch;gap:10px;align-items:center;margin:5px 0}.track{background:#e8eeeb;height:8px;border-radius:4px}.track i{display:block;height:100%;background:#28745e;border-radius:4px}
.composition{display:flex;flex-wrap:wrap;align-items:center;gap:12px}.ring{width:132px;height:132px;border-radius:50%;display:grid;place-items:center}.ring strong{background:white;width:88px;height:88px;border-radius:50%;display:grid;place-items:center}.key{list-style:none;margin:0;padding:0}.key li{display:flex;align-items:center;gap:8px;overflow-wrap:anywhere}.swatch{width:10px;height:10px;flex:none}.stack{display:flex;height:22px;max-width:750px;margin-bottom:9px}.summary li{margin:3px 0}figcaption{margin-top:8px}
'''
COLORS = ('#286f59', '#78a995', '#b6894d', '#607c95', '#a191a3', '#b9cac3')
MUTEX = {'以上都不选', '以上都没有', '以上都不想看到', '都不关注', '我都不太关注',
         '这些变化都不会让我考虑买下', '记不清了', '都还挺新鲜，没有觉得腻', 'none of the above'}
OTHER = re.compile(r'^(?:其他(?:原因|选项|方面|版本|游戏类型)?(?:[（(](?:请注明|请填写)[)）])?|other(?: \(please specify\))?)$', re.I)
TYPES = {'single': '单选题', 'multi': '多选题', 'scale': '评分题', 'text': '开放题'}


def integer(value):
    return int(Decimal(str(value)).quantize(Decimal('1'), rounding=ROUND_HALF_UP))


def percent(value):
    return '—' if value is None else f'{integer(Decimal(str(value)) * 100)}%'


def prose(text):
    return escape(re.sub(r'(\d+(?:\.\d+)?)\s*[%％]',
                         lambda m: f'{integer(m[1])}%', text))


def options_for(question):
    def key(option):
        label = option['label'].strip()
        mutex = option.get('mutex', label.casefold() in MUTEX)
        other = option.get('other', bool(OTHER.fullmatch(label)))
        return (2 if mutex else 1 if other else 0,
                -(option.get('pct') if option.get('pct') is not None else -1)
                if question['type'] == 'multi' and not (mutex or other) else 0)
    return sorted(question.get('options', []), key=key)


def label_of(question):
    title = re.sub(r'^Q\d+(?:\s*[.．、:：]\s*|\s+)', '', question['title'], flags=re.I)
    return re.sub(r'\s*[（(](?:单选|多选|评分|量表|开放)(?:题)?[）)]\s*$', '', title)


def list_html(items):
    return '<ul>' + ''.join(f'<li>{prose(item)}</li>' for item in items) + '</ul>'


def chart(options, kind, n):
    entries = [(escape(item['label']), item.get('pct'), COLORS[i % len(COLORS)])
               for i, item in enumerate(options)]
    if not entries:
        return ''
    total = sum(v for _, v, _ in entries if v is not None)
    composition = all(v is not None for _, v, _ in entries) and math.isclose(total, 1, abs_tol=.002)
    if composition and (kind == 'scale' or (kind == 'single' and len(entries) <= 6)):
        legend = '<ul class="key">' + ''.join(
            f'<li><i class="swatch" style="background:{c}"></i>{label}<strong>{percent(v)}</strong></li>'
            for label, v, c in entries) + '</ul>'
        if kind == 'scale':
            return '<div class="stack">' + ''.join(
                f'<i style="width:{v*100:.6f}%;background:{c}"></i>' for _, v, c in entries) + '</div>' + legend
        edges, start = [], 0
        for _, v, c in entries:
            end = start + v / total * 100
            edges.append(f'{c} {start:.6f}% {end:.6f}%')
            start = end
        return (f'<div class="composition"><div class="ring" style="background:conic-gradient({",".join(edges)})">'
                f'<strong>n={n:,}</strong></div>{legend}</div>')
    return '<ul class="bars">' + ''.join(
        f'<li><span>{label}</span><span class="track"><i style="width:{(v or 0)*100:.6f}%"></i></span><b>{percent(v)}</b></li>'
        for label, v, _ in entries) + '</ul>'


def split_dimensions(dimensions):
    batch, width = [], 0
    for dimension in dimensions:
        size = len(dimension['groups'])
        if batch and width + size > 11:
            yield batch
            batch, width = [], 0
        batch.append(dimension)
        width += size
    if batch:
        yield batch


def flagged(cell, n):
    p, delta = cell.get('p'), cell.get('delta_pp')
    return (n >= 30 and cell.get('pct') is not None and p is not None
            and delta is not None and p < .01 and abs(delta) >= 5)


def cross_table(question, options, dimensions, title, foot):
    groups = [(d, g) for d in dimensions for g in d['groups']]
    names = '、'.join(d['name'] for d in dimensions)
    findings = []
    for dimension, group in groups:
        for option in options:
            cell = group['cells'].get(option['label'], {})
            if group['n'] >= 100 and flagged(cell, group['n']):
                findings.append((dimension['name'], group['label'], option['label'], cell))
    findings.sort(key=lambda finding: -abs(finding[3]['delta_pp']))
    summaries = {}
    for dim, group, label, cell in findings:
        key = (dim, group)
        if len(summaries) >= 3 and key not in summaries:
            continue
        values = summaries.setdefault(key, [])
        if len(values) < 2:
            sign = '高' if cell['delta_pp'] > 0 else '低'
            values.append(f'{escape(label)}（{percent(cell["pct"])}，较同维度总体{sign}{integer(abs(cell["delta_pp"]))}pp）')
    lines = ''.join(f'<li><strong>{escape(group)}（{escape(dim)}）</strong>：{"、".join(values)}。</li>'
                    for (dim, group), values in summaries.items())
    if not lines:
        lines = '<li>本表未发现达到重点差异展示门槛的选项。</li>'
    heads = ''.join(f'<th scope="colgroup" colspan="{len(d["groups"])}">{escape(d["name"])}</th>' for d in dimensions)
    cols = ''.join(f'<th scope="col">{escape(g["label"])}<br><small>n={g["n"]:,}</small></th>' for _, g in groups)
    rows = []
    for option in options:
        label = option['label']
        cells = []
        for _, group in groups:
            cell = group['cells'].get(label)
            if not cell or not group['n'] or cell.get('pct') is None:
                cells.append('<td>—</td>')
                continue
            cls, badge = '', ''
            if flagged(cell, group['n']):
                delta = cell['delta_pp']
                cls = ' class="up"' if delta > 0 else ' class="down"'
                badge = f' {"▲" if delta > 0 else "▼"}{integer(abs(delta))}'
            cells.append(f'<td{cls}>{percent(cell["pct"])}{badge}</td>')
        rows.append(f'<tr><th scope="row">{escape(label)}</th><td>{percent(option["pct"])}</td>{"".join(cells)}</tr>')
    return (f'<div class="table-block"><div class="tkey"><strong>重点差异</strong><ul>{lines}</ul></div>'
            f'<div class="scroll"><table><caption>{title} <small>有效样本 n={question["n"]:,} ｜ 分组：{escape(names)}</small></caption>'
            f'<thead><tr><th rowspan="2">选项</th><th rowspan="2">总体</th>{heads}</tr><tr>{cols}</tr></thead>'
            f'<tbody>{"".join(rows)}</tbody></table></div><div class="note">{foot}</div></div>')


def render(data):
    title = escape(data['title'])
    sections = data['sections']
    nav = ''.join(f'<a href="#s{i}">{escape(s["title"])}</a>' for i, s in enumerate(sections))
    parts = [f'<!doctype html><html lang="zh-CN"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
             f'<title>{title}</title><style>{CSS}</style><main><h1>{title}</h1><nav>{nav}</nav>',
             '<div class="summary"><h2>核心结论</h2>' + list_html(data['summary']) + '</div>',
             '<p class="note">有效样本按题计算。显著性检验：该组 vs 同维度其余有效样本；▲▼与 pp：分组 − 同维度总体（可能不同于报告总体列）。'
             '标记门槛：p &lt; 0.01、差值至少 5pp、组内 n ≥ 30；重点差异另要求组内 n ≥ 100。</p>']
    if data.get('metadata'):
        metadata = ''.join(f'<li>{escape(item)}</li>' for item in data['metadata'])
        parts.append(f'<h2>数据说明</h2><ul>{metadata}</ul>')
    if data.get('profiles'):
        parts.append('<h2>样本画像</h2>')
        for profile in data['profiles']:
            counts = profile['counts']
            omitted = profile.get('exclude', ['不愿透露', '不愿意透露', '不愿披露', '不愿回答',
                                            '不愿意回答', '拒答', '保密', '不愿告知'])
            included = {label: n for label, n in counts.items() if label.strip() not in omitted}
            n, all_n = sum(included.values()), sum(counts.values())
            entries = [{'label': label, 'pct': count / n} for label, count in included.items()] if n else []
            rate = percent(n / all_n) if all_n else '—'
            parts.append(f'<figure><h3>{escape(profile["title"])}</h3>{chart(entries, "single", n)}'
                         f'<figcaption>仅已披露样本归一化，n={n:,} ｜ 披露率 {rate}</figcaption></figure>')
    for i, section in enumerate(sections):
        parts.append(f'<section id="s{i}"><h2>{escape(section["title"])}</h2><p><strong>{prose(section["conclusion"])}</strong></p>')
        for field in ('evidence', 'insights'):
            if section.get(field):
                parts.append(list_html(section[field]))
        for question in section.get('questions', []):
            heading = escape(label_of(question))
            foot = f'题型：{TYPES[question["type"]]} ｜ Q：“{escape(question["prompt"])}”'
            if question.get('base'):
                foot += ' ｜ 作答对象：' + escape(question['base'])
            options = options_for(question)
            parts.append(f'<figure><h3>{heading} <small>有效样本 n={question["n"]:,}</small></h3>'
                         f'{chart(options, question["type"], question["n"])}<figcaption>{foot}</figcaption></figure>')
            for dimensions in split_dimensions(question.get('dimensions', [])):
                parts.append(cross_table(question, options, dimensions, heading, foot))
        parts.append('</section>')
    if data.get('limitations'):
        parts.append('<h2>方法与限制</h2>' + list_html(data['limitations']))
    return ''.join(parts) + '</main></html>'


def main():
    parser = argparse.ArgumentParser(description='从经核对的结构化问卷结果生成离线 HTML 报告')
    parser.add_argument('--input', required=True, type=Path)
    parser.add_argument('--output', required=True, type=Path)
    args = parser.parse_args()
    try:
        data = json.loads(args.input.read_text(encoding='utf-8-sig'))
        args.output.write_text(render(data), encoding='utf-8')
    except (OSError, ValueError, TypeError, KeyError, ArithmeticError) as exc:
        print(json.dumps({'status': 'error', 'error': str(exc)}, ensure_ascii=False))
        return 1
    print(json.dumps({'status': 'success', 'output_path': str(args.output)}, ensure_ascii=False))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
