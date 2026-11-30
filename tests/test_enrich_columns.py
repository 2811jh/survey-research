from pathlib import Path
import sys

import pandas as pd

sys.path.insert(0, str(Path(__file__).parents[1] / 'scripts'))
from enrich_columns import enrich


def test_date_at_last_column_gets_week_then_month(tmp_path):
    source = tmp_path / 'input.csv'
    pd.DataFrame({'日期': ['2026-11-30']}).to_csv(source, index=False)
    result = enrich(str(source), ['日期'], True, True)
    assert result['status'] == 'success'
    assert list(pd.read_csv(result['output_path']).columns) == ['日期', '日期_周', '日期_月']


def test_multiple_date_columns_keep_derivatives_adjacent(tmp_path):
    source = tmp_path / 'input.csv'
    pd.DataFrame({'开始': ['2026-11-29'], '结束': ['2026-11-30'], '值': [1]}).to_csv(source, index=False)
    result = enrich(str(source), ['开始', '结束'], True, True)
    assert list(pd.read_csv(result['output_path']).columns) == ['开始', '开始_周', '开始_月', '结束', '结束_周', '结束_月', '值']
