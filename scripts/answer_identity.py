import hashlib
import pandas as pd


def answer_ids(frame):
    for column in ('答案唯一标识', 'response_id'):
        if column in frame:
            values = frame[column]
            if values.notna().all() and values.astype(str).str.strip().ne('').all() and values.astype(str).is_unique:
                return values.astype(str).tolist(), column
    hashes = pd.util.hash_pandas_object(frame.astype(str), index=False).to_numpy().tobytes()
    digest = hashlib.sha256(hashes).hexdigest()
    return [f'local:{digest}:{i}' for i in range(len(frame))], 'snapshot_row'
