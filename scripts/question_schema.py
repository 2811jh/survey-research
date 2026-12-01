import json
from pathlib import Path


def load_schema(path, columns):
    schema = json.loads(Path(path).read_text(encoding='utf-8-sig'))
    questions = schema.get('questions', {})
    for column, item in questions.items():
        if column not in columns:
            raise ValueError(f'题目映射列不存在: {column}')
        if item.get('type') not in {'single', 'multi', 'scale', 'nps', 'text', 'meta'}:
            raise ValueError(f'未知题型: {column}')
        if item['type'] == 'multi' and item.get('denominator') not in {'answered', 'all'}:
            raise ValueError(f'多选题须声明分母口径: {column}')
        if item['type'] in {'scale', 'nps'} and not item.get('allowed'):
            raise ValueError(f'量尺须声明允许编码: {column}')
    return schema


def schema_for_file(path, frame):
    candidate = Path(str(path) + '.schema.json')
    if not candidate.exists():
        return None
    schema = load_schema(candidate, frame.columns)
    validate_values(frame, schema)
    return schema


def validate_values(frame, schema):
    import pandas as pd
    for column, item in schema.get('questions', {}).items():
        allowed = item.get('allowed')
        if allowed is None:
            continue
        values = frame[column].dropna()
        if all(isinstance(value, (int, float)) for value in allowed):
            values = pd.to_numeric(values, errors='coerce')
        if not values.isin(allowed).all():
            raise ValueError(f'存在映射之外的编码: {column}')


def multi_denominator(frame, columns, schema=None):
    import pandas as pd
    definitions = (schema or {}).get('questions', {})
    modes = {definitions[c]['denominator'] for c in columns if c in definitions and definitions[c]['type'] == 'multi'}
    if len(modes) > 1:
        raise ValueError('同组多选题分母口径不一致')
    mode = next(iter(modes), 'selected')
    if mode == 'all':
        return pd.Series(True, index=frame.index)
    if mode == 'answered':
        return frame[columns].notna().any(axis=1)
    return (frame[columns] == 1).any(axis=1)


def apply_classification(classification, schema):
    result = {key: value.copy() for key, value in classification.items()}
    result['schema'] = schema
    for column, item in schema.get('questions', {}).items():
        for key in ('single_choice', 'text', 'meta', 'excluded', 'valid_for_crosstab'):
            result[key] = [value for value in result.get(key, []) if value != column]
        for key in ('multi_choice', 'matrix_scale'):
            result[key] = {root: [c for c in cols if c != column] for root, cols in result.get(key, {}).items()}
            result[key] = {root: cols for root, cols in result[key].items() if cols}
        kind = item['type']
        if kind in {'meta', 'text'}:
            result[kind].append(column)
        elif kind == 'multi':
            root = item.get('group', column)
            result['multi_choice'].setdefault(root, []).append(column)
            if root not in result['valid_for_crosstab']:
                result['valid_for_crosstab'].append(root)
        else:
            result['single_choice'].append(column)
            result['valid_for_crosstab'].append(column)
    return result
