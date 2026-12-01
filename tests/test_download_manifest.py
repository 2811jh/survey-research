import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parents[1] / 'scripts'))
from download_manifest import record_download, reusable


def test_manifest_requires_exact_context_and_content(tmp_path):
    path = tmp_path / 'data.csv'
    path.write_text('a\n1\n', encoding='utf-8')
    context = {'survey_id': 1, 'begin': 10, 'end': 20, 'cleaning': 'x'}
    assert not reusable(path, context)
    record_download(path, context)
    assert reusable(path, context)
    assert not reusable(path, dict(context, end=30))
    assert not reusable(path, dict(context, cleaning='y'))
    path.write_text('a\n2\n', encoding='utf-8')
    assert not reusable(path, context)


def test_malformed_manifest_is_cache_miss(tmp_path):
    path = tmp_path / 'data.csv'
    path.write_text('a\n1\n', encoding='utf-8')
    for payload in ('null', '[]', '1', '{broken'):
        Path(str(path) + '.manifest.json').write_text(payload, encoding='utf-8')
        assert not reusable(path, {})


def test_manifest_records_download_time(tmp_path):
    import json
    from datetime import datetime
    path = tmp_path / 'data.csv'
    path.write_text('a\n1\n', encoding='utf-8')
    record_download(path, {})
    saved = json.loads(Path(str(path) + '.manifest.json').read_text(encoding='utf-8'))
    assert datetime.fromisoformat(saved['downloaded_at']).tzinfo is not None
