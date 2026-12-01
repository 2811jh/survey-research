import hashlib
import json
from pathlib import Path
from datetime import datetime, timezone


def fingerprint(value):
    return hashlib.sha256(json.dumps(value, sort_keys=True, ensure_ascii=False).encode('utf-8')).hexdigest()


def file_hash(path):
    digest = hashlib.sha256()
    with open(path, 'rb') as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b''):
            digest.update(chunk)
    return digest.hexdigest()


def record_download(path, context):
    target = Path(str(path) + '.manifest.json')
    target.write_text(json.dumps({'context': context, 'sha256': file_hash(path),
                                  'downloaded_at': datetime.now(timezone.utc).isoformat()},
                                 ensure_ascii=False, indent=2), encoding='utf-8')


def reusable(path, context):
    try:
        saved = json.loads(Path(str(path) + '.manifest.json').read_text(encoding='utf-8'))
        return saved['context'] == context and saved['sha256'] == file_hash(path)
    except (OSError, ValueError, KeyError, TypeError):
        return False
