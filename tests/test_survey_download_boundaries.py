from datetime import datetime
from pathlib import Path
import sys
from unittest.mock import Mock

import pytest

sys.path.insert(0, str(Path(__file__).parents[1] / 'scripts'))
from survey_download import SurveyDownloader


def downloader():
    client = SurveyDownloader.__new__(SurveyDownloader)
    client.check_auth = Mock(return_value=True)
    client.search_surveys = Mock(return_value={'status': 'success', 'surveys': [{'id': 1, 'name': 'test', 'status': 1, 'responses': 10}]})
    client.get_question_list = Mock(return_value=[])
    client.get_create_time = Mock(return_value=None)
    client.platform = 'cn'
    client.get_clean_conditions = Mock(return_value={'resultCode': 100, 'data': {'enabled': 0, 'conditions': []}})
    client.trigger_export = Mock(return_value={'status': 'error', 'message': 'stop after capture'})
    return client


def test_basic_stats_excludes_personal_identifiers():
    import pandas as pd
    from basic_stats import _build_question_structure
    frame = pd.DataFrame({'答案唯一标识': ['id1'], 'Q67.怎么称呼您？（姓名）': ['test'], 'Q1.整体满意度': [5]})
    questions = _build_question_structure(frame)
    assert [q['qid'] for q in questions] == ['Q1']


def test_end_date_includes_whole_day(tmp_path):
    client = downloader()
    client.run(survey_id=1, start_date='2026-11-29', end_date='2026-11-30', output_dir=str(tmp_path))
    end = client.trigger_export.call_args.args[3]
    assert datetime.fromtimestamp(end / 1000) == datetime(2026, 11, 30, 23, 59, 59, 999000)


def test_failed_cleaning_stops_export(tmp_path):
    client = downloader()
    client.auto_clean = Mock(return_value={'status': 'error', 'message': 'clean failed'})
    result = client.run(survey_id=1, clean=True, output_dir=str(tmp_path))
    assert result['status'] == 'error'
    client.trigger_export.assert_not_called()


def test_single_csv_footer_removed_and_original_preserved(tmp_path):
    import pandas as pd
    client = downloader()
    client.base_url = 'https://example.invalid'
    payload = '序号,结束答题时间\n1,2026-11-30 12:00:00\n网易内部文件，泄密必究！！！,\n'.encode('utf-8-sig')
    response = Mock(status_code=200, headers={'content-disposition': 'attachment; filename=data.csv'})
    response.iter_content.return_value = [payload]
    client.session = Mock()
    client.session.get.return_value = response
    output = Path(client.download_file(1, 1, str(tmp_path)))
    assert len(pd.read_csv(output)) == 1
    assert (tmp_path / '_raw' / output.name).read_bytes() == payload


def test_cache_state_failure_does_not_block_export(tmp_path):
    import requests
    client = downloader()
    client.get_clean_conditions.side_effect = requests.RequestException('unavailable')
    client.run(survey_id=1, output_dir=str(tmp_path), skip_existing=True)
    client.trigger_export.assert_called_once()


def test_run_reuses_only_matching_download(tmp_path):
    client = downloader()
    client.trigger_export.return_value = {'resultCode': 100}
    client.wait_for_export = Mock(return_value={'status': 'success'})
    def download(survey_id, data_type, output_dir, *args, **kwargs):
        label = '文本数据' if data_type == 0 else '量化数据'
        path = tmp_path / f'survey_1【{label}】.csv'
        path.write_text('answer\n1\n', encoding='utf-8')
        return str(path)
    client.download_file = Mock(side_effect=download)
    args = dict(survey_id=1, output_dir=str(tmp_path), skip_existing=True,
                start_date='2026-11-29', end_date='2026-11-30', download_stat=False)
    client.run(**args)
    assert client.download_file.called
    client.trigger_export.reset_mock()
    client.download_file.reset_mock()
    result = client.run(**args)
    assert result['skipped'] is True
    client.trigger_export.assert_not_called()
    client.download_file.assert_not_called()
    client.get_clean_conditions.return_value = {'resultCode': 100, 'data': {'enabled': 1}}
    client.run(**args)
    assert client.trigger_export.called


def test_default_desktop_download_reports_disabled_rules_without_writing(tmp_path, monkeypatch):
    import survey_download
    client = downloader()
    desktop = tmp_path / 'Desktop'
    desktop.mkdir()
    monkeypatch.setattr(survey_download, '_desktop_directory', lambda: str(desktop), raising=False)
    rules = [{'and': [{'name': 'TIME_SPAN', 'op': 'LT', 'values': [30]}]}]
    client.get_clean_conditions.return_value = {'resultCode': 100, 'data': {'enabled': 0, 'conditions': rules}}
    client.set_clean_conditions = Mock()
    client.auto_clean = Mock()
    client.trigger_export.return_value = {'resultCode': 100}
    client.wait_for_export = Mock(return_value={'status': 'success'})

    def download(survey_id, data_type, output_dir, *args, **kwargs):
        path = Path(output_dir) / 'data.csv'
        path.write_text('a\n1\n', encoding='utf-8')
        return str(path)

    client.download_file = Mock(side_effect=download)
    result = client.run(survey_id=1, export_type='quantified', download_stat=False)
    assert result['output_dir'] == str(desktop / 'test_1')
    assert Path(result['files']['quantified_data']).is_file()
    assert result['cleaning']['status'] == 'disabled'
    assert result['cleaning']['conditions'] == rules
    assert '30' in result['cleaning']['rules'][0]
    client.set_clean_conditions.assert_not_called()
    client.auto_clean.assert_not_called()


def test_clean_preview_compares_existing_rules_without_writing():
    client = downloader()
    client.get_question_detail = Mock(return_value=[])
    prior = [{'and': [{'name': 'TIME_SPAN', 'op': 'LT', 'values': [20]}]}]
    client.get_clean_conditions.return_value = {'resultCode': 100, 'data': {'enabled': 1, 'conditions': prior}}
    client.set_clean_conditions = Mock()
    result = client.auto_clean(1, dry_run=True)
    assert result['current_cleaning']['conditions'] == prior
    assert result['rule_changes']['removed'] == prior
    assert len(result['rule_changes']['added']) == 2
    client.set_clean_conditions.assert_not_called()


def test_readback_mismatch_stops_clean_download(tmp_path, monkeypatch):
    import survey_download
    monkeypatch.setattr(survey_download, '_SCRIPT_DIR', str(tmp_path))
    client = downloader()
    client.get_question_detail = Mock(return_value=[])
    client.get_clean_conditions.return_value = {'resultCode': 100, 'data': {'enabled': 0, 'conditions': []}}
    client.set_clean_conditions = Mock(return_value={'resultCode': 100})
    result = client.run(survey_id=1, clean=True, output_dir=str(tmp_path))
    assert result['status'] == 'error'
    assert '回读' in result['clean']['message']
    assert Path(result['clean']['backup']).is_file()
    client.set_clean_conditions.assert_called_once()
    client.trigger_export.assert_not_called()


@pytest.mark.parametrize(('threshold', 'passes'), [('30', True), ('35', False)])
def test_clean_download_verifies_time_span_readback(tmp_path, monkeypatch, threshold, passes):
    import survey_download
    monkeypatch.setattr(survey_download, '_SCRIPT_DIR', str(tmp_path))
    client = downloader()
    client.get_question_detail = Mock(return_value=[])
    actual_rules = [
        {'and': [{'name': 'TIME_SPAN', 'op': 'LT', 'values': [threshold]}]},
        {'and': [{'name': 'ALL_ANSWER', 'op': 'EQ', 'values': []}]},
    ]
    client.get_clean_conditions.side_effect = [
        {'resultCode': 100, 'data': {'enabled': 0, 'conditions': []}},
        {'resultCode': 100, 'data': {'enabled': 1, 'conditions': actual_rules}},
    ]
    client.set_clean_conditions = Mock(return_value={'resultCode': 100})
    client.trigger_export.return_value = {'resultCode': 100}
    client.wait_for_export = Mock(return_value={'status': 'success'})
    path = tmp_path / 'answers.csv'
    path.write_text('answer\n1\n', encoding='utf-8')
    client.download_file = Mock(return_value=str(path))

    result = client.run(survey_id=1, clean=True, output_dir=str(tmp_path),
                        export_type='quantified', download_stat=False)

    client.set_clean_conditions.assert_called_once_with(1, [
        {'and': [{'name': 'TIME_SPAN', 'op': 'LT', 'values': [30]}]},
        {'and': [{'name': 'ALL_ANSWER', 'op': 'EQ', 'values': []}]},
    ], enabled=1)
    if passes:
        assert result['status'] == 'success'
        assert result['cleaning']['conditions'] == actual_rules
        assert result['files']['quantified_data'] == str(path)
    else:
        assert result['status'] == 'error'
        client.trigger_export.assert_not_called()
