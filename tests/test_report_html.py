import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]


class HtmlReportTests(unittest.TestCase):
    def test_render_synthetic_report(self):
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / 'input.json'
            output = Path(folder) / 'report.html'
            source.write_text(json.dumps({
                'title': '服务体验', 'summary': ['核心结论样例 46.6％'],
                'metadata': ['有效率 96.4%'],
                'sections': [{'title': '服务', 'conclusion': '章节结论样例', 'questions': [{
                    'title': 'Q4. 接触渠道（多选）', 'prompt': '您通过哪些渠道接触？',
                    'type': 'multi', 'n': 100,
                    'options': [{'label': '待核实', 'pct': None},
                                {'label': '无渠道', 'pct': .7, 'mutex': True},
                                {'label': '其他', 'pct': .6},
                                {'label': '其他游戏', 'pct': .466}],
                    'dimensions': [{'name': name, 'groups': [{'label': name + str(i), 'n': 50,
                        'cells': {'其他游戏': {'pct': .6, 'p': .001, 'delta_pp': 13.4},
                                  '其他': {'pct': .2, 'p': None, 'delta_pp': None}}} for i in range(6)]}
                        for name in ['活跃', '年龄']],
                }]}],
                'profiles': [{'title': '年龄', 'counts': {'成年': 30, '未成年': 10, '不愿透露': 50, '不愿回答': 10}}],
            }, ensure_ascii=False), encoding='utf-8')
            result = subprocess.run([sys.executable, str(ROOT / 'scripts/report_html.py'),
                '--input', str(source), '--output', str(output)], capture_output=True, encoding='utf-8', env={**__import__('os').environ, 'PYTHONUTF8': '1'})
            self.assertEqual(result.returncode, 0, result.stderr)
            h = output.read_text(encoding='utf-8')
            self.assertIn('章节结论样例', h)
            self.assertIn('核心结论样例 47%', h)
            self.assertIn('有效率 96.4%', h)
            self.assertIn('披露率 40%', h)
            self.assertIn('75%', h)
            self.assertIn('<td>20%</td>', h)
            self.assertIn('<td>—</td>', h)
            chart = h.split('<ul class="bars">')[1].split('</ul>')[0]
            self.assertLess(chart.index('其他游戏'), chart.index('>其他<'))
            self.assertLess(chart.index('>其他<'), chart.index('无渠道'))
            self.assertNotIn('不愿透露', h)
            self.assertIn('分组 − 同维度总体', h)
            self.assertIn('其余有效样本', h)
            self.assertNotIn('Q4.', h)
            self.assertEqual(h.count('<table>'), 2)
            self.assertEqual(h.count('您通过哪些渠道接触？'), 3)
            for block in h.split('<tbody>')[1:]:
                rows = block.split('</tbody>')[0]
                self.assertLess(rows.index('其他游戏'), rows.index('>其他<'))
                self.assertLess(rows.index('>其他<'), rows.index('无渠道'))
            self.assertLess(h.index('重点差异'), h.index('<caption>'))

    def test_explicit_route_keeps_markdown_default(self):
        skill = (ROOT / 'SKILL.md').read_text(encoding='utf-8')
        self.assertIn('默认生成简洁 Markdown', skill)
        self.assertIn('仅在用户明确要求生成 HTML 报告时', skill)
        self.assertTrue((ROOT / 'references/10-html-report-workflow.md').exists())
