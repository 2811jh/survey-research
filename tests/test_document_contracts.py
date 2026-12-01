from pathlib import Path
import re
import subprocess
import sys

ROOT = Path(__file__).parents[1]


def test_reference_targets_exist():
    files = [ROOT / 'SKILL.md', *list((ROOT / 'references').glob('*.md'))]
    for file in files:
        text = file.read_text(encoding='utf-8')
        for name in re.findall(r'(?<![\w/-])(?:references/)?(\d{2}-[a-z-]+\.md)', text):
            assert (ROOT / 'references' / name).is_file(), (file.name, name)


def test_cli_entrypoints_parse_without_credentials():
    for name in ['basic_stats', 'crosstab', 'text_extract', 'text_export', 'survey_drift', 'survey_excel', 'enrich_columns', 'report_export', 'clean_snapshot']:
        result = subprocess.run([sys.executable, '-X', 'utf8', str(ROOT / 'scripts' / (name + '.py')), '--help'], capture_output=True)
        assert result.returncode == 0, (name, result.stderr)
