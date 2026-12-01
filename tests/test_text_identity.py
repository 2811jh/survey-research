import sys
from pathlib import Path
import pandas as pd
import pytest

sys.path.insert(0, str(Path(__file__).parents[1] / 'scripts'))
from text_extract import clean_column_texts
from text_export import _attach_meta_columns


def test_short_meaningful_answers_retained_and_audited():
    frame = pd.DataFrame({'满意原因': ['很好', '无', '5', '。', '', None]})
    result = clean_column_texts(frame, '满意原因', sample_n=0)
    assert result['texts'] == ['很好', '无', '5']
    assert result['filter_counts']['empty'] == 2
    assert result['filter_counts']['punctuation'] == 1
    assert len(result['records']) == 3


def test_ids_survive_sampling_and_duplicate_texts():
    frame = pd.DataFrame({'答案唯一标识': ['a', 'b'], '建议': ['增加福利', '增加福利'], '分组': ['甲', '乙']})
    result = clean_column_texts(frame, '建议', sample_n=0)
    details = list(reversed(result['records']))
    _attach_meta_columns(details, frame, '建议', ['分组'])
    assert [d['_meta']['分组'] for d in details] == ['乙', '甲']


def test_ambiguous_legacy_text_matching_rejected():
    frame = pd.DataFrame({'建议': ['增加福利', '增加福利'], '分组': ['甲', '乙']})
    with pytest.raises(ValueError, match='ID|标识'):
        _attach_meta_columns([{'text': '增加福利'}], frame, '建议', ['分组'])
