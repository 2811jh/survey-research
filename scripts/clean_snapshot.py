import argparse
import json
from pathlib import Path
from datetime import datetime, timezone


def snapshot(client, survey_id, path):
    response = client.get_clean_conditions(survey_id)
    data = response.get('data') if isinstance(response, dict) and response.get('resultCode') == 100 else None
    if not isinstance(data, dict) or data.get('enabled') not in (0, 1) or not isinstance(data.get('conditions'), list):
        raise ValueError('无法读取完整清洗配置，禁止继续修改')
    result = {'platform': client.platform, 'survey_id': survey_id, 'created_at': datetime.now(timezone.utc).isoformat(),
              'state': {'enabled': data['enabled'], 'conditions': data['conditions']}}
    with Path(path).open('x', encoding='utf-8') as stream:
        json.dump(result, stream, ensure_ascii=False, indent=2)
    return result


def restore(client, survey_id, path, apply=False):
    saved = json.loads(Path(path).read_text(encoding='utf-8'))
    if saved['platform'] != client.platform or saved['survey_id'] != survey_id:
        raise ValueError('快照的平台或问卷 ID 不匹配')
    current = client.get_clean_conditions(survey_id)
    if current.get('resultCode') != 100:
        raise ValueError('无法读取当前清洗配置')
    if not apply:
        return {'status': 'preview', 'current': current['data'], 'restore': saved['state']}
    backup = str(path) + '.before-restore-' + datetime.now().strftime('%Y%m%d%H%M%S%f') + '.json'
    snapshot(client, survey_id, backup)
    state = saved['state']
    result = client.set_clean_conditions(survey_id, state['conditions'], enabled=state['enabled'])
    if result.get('resultCode') != 100:
        raise ValueError('恢复失败，原配置已备份')
    actual = client.get_clean_conditions(survey_id)
    if actual.get('resultCode') != 100 or any(actual['data'].get(k) != v for k, v in state.items()):
        raise ValueError('恢复后回读不一致，需要人工核验；不要自动重试写入')
    return {'status': 'success', 'backup': backup}


def main():
    from survey_download import SurveyDownloader
    parser = argparse.ArgumentParser()
    parser.add_argument('command', choices=['snapshot', 'restore'])
    parser.add_argument('--platform', choices=['cn', 'global'], required=True)
    parser.add_argument('--id', type=int, required=True)
    parser.add_argument('--file', required=True)
    parser.add_argument('--apply', action='store_true')
    args = parser.parse_args()
    client = SurveyDownloader(platform=args.platform)
    result = snapshot(client, args.id, args.file) if args.command == 'snapshot' else restore(client, args.id, args.file, args.apply)
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
