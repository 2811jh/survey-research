import json
from pathlib import Path
import sys
import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).parents[1] / 'scripts'))
from question_schema import schema_for_file
from load_and_classify import classify_columns


def test_explicit_question_type_overrides_heuristic(tmp_path):
    path = tmp_path / 'data.csv'
    frame = pd.DataFrame({'Q1.编码': [1, 2], 'Q2.备注': ['a', 'b']})
    Path(str(path) + '.schema.json').write_text(json.dumps({'questions': {'Q1.编码': {'type': 'text'}}}), encoding='utf-8')
    schema = schema_for_file(path, frame)
    assert 'Q1.编码' in classify_columns(frame, schema)['text']


def test_unknown_codes_block_analysis(tmp_path):
    path = tmp_path / 'data.csv'
    frame = pd.DataFrame({'满意度': [1, 99]})
    Path(str(path) + '.schema.json').write_text(json.dumps({'questions': {'满意度': {'type': 'scale', 'allowed': [1, 2, 3, 4, 5]}}}), encoding='utf-8')
    with pytest.raises(ValueError, match='编码'):
        schema_for_file(path, frame)


def test_basic_stats_respects_explicit_text_type(tmp_path):
    from basic_stats import run_basic_stats
    path = tmp_path / 'data.csv'
    pd.DataFrame({'Q1.编码': [1, 2]}).to_csv(path, index=False)
    Path(str(path) + '.schema.json').write_text(json.dumps({'questions': {'Q1.编码': {'type': 'text'}}}), encoding='utf-8')
    result = run_basic_stats(str(path))
    assert result['questions'] == []


def test_multi_schema_retains_grouped_options():
    frame = pd.DataFrame({'Q1:甲': [1, 0], 'Q1:乙': [0, 1]})
    schema = {'questions': {c: {'type': 'multi', 'group': 'Q1', 'denominator': 'answered'} for c in frame}}
    result = classify_columns(frame, schema)
    assert result['multi_choice']['Q1'] == list(frame.columns)
