from datetime import datetime
from pathlib import Path
import sys
from unittest.mock import Mock

sys.path.insert(0, str(Path(__file__).parents[1] / 'scripts'))
from survey_download import SurveyDownloader


def downloader():
    client = SurveyDownloader.__new__(SurveyDownloader)
    client.check_auth = Mock(return_value=True)
    client.search_surveys = Mock(return_value={'status': 'success', 'surveys': [{'id': 1, 'name': 'test', 'status': 1, 'responses': 10}]})
    client.get_question_list = Mock(return_value=[])
    client.get_create_time = Mock(return_value=None)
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
