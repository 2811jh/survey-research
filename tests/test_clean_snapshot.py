from pathlib import Path
import sys
from unittest.mock import Mock
import pytest

sys.path.insert(0, str(Path(__file__).parents[1] / 'scripts'))
from clean_snapshot import snapshot, restore


def test_snapshot_preview_and_restore(tmp_path):
    client = Mock(platform='cn')
    state = {'enabled': 0, 'conditions': []}
    client.get_clean_conditions.return_value = {'resultCode': 100, 'data': state}
    client.set_clean_conditions.return_value = {'resultCode': 100}
    path = tmp_path / 'snapshot.json'
    snapshot(client, 1, path)
    assert restore(client, 1, path)['status'] == 'preview'
    client.set_clean_conditions.assert_not_called()
    assert restore(client, 1, path, apply=True)['status'] == 'success'
    client.set_clean_conditions.assert_called_once_with(1, [], enabled=0)
    with pytest.raises(ValueError, match='不匹配'):
        restore(client, 2, path, apply=True)


def test_snapshot_read_failure_blocks_write(tmp_path):
    client = Mock(platform='cn')
    client.get_clean_conditions.return_value = {'resultCode': 500}
    with pytest.raises(ValueError):
        snapshot(client, 1, tmp_path / 'snapshot.json')
    client.set_clean_conditions.assert_not_called()
