"""The versioned business snapshot shipped alongside the managed workbook."""

from hashlib import sha256
import json
from pathlib import PurePosixPath
import re

from invoice import PARSE_KINDS, read_json, save_json
from workbook import BUSINESS_REVIEW_LAYOUT, BUYER_LAYOUT, RECORD_LAYOUT, detail_records, record_id


SNAPSHOT = '.invoice-data.json'
SCHEMA = 1
RESULT_FIELDS = ('input', 'layout_version', 'evidence_dir', 'evidence_kinds', 'files', 'groups')
SHA256 = re.compile(r'[a-f0-9]{64}')


def checksum(data):
    return sha256(json.dumps(data, sort_keys=True, ensure_ascii=False, allow_nan=False,
                             separators=(',', ':')).encode('utf-8')).hexdigest()


def make_snapshot(result, workbook_hash):
    state = {key: result[key] for key in RESULT_FIELDS}
    if state['layout_version'] >= RECORD_LAYOUT:
        state.update(last_batch=result['last_batch'], record_groups=result['record_groups'],
                     last_record_group=result['last_record_group'])
    state['files'] = []
    for original in result['files']:
        entry = dict(original)
        if entry.get('kind') in PARSE_KINDS:
            entry['identities'] = [[record_id(entry, pos), key] for pos, _, key in detail_records(entry)]
        state['files'].append(entry)
    return {'schema': SCHEMA, 'workbook_sha256': workbook_hash,
            'data_sha256': checksum(state), 'data': state}


def read_snapshot(path):
    document = read_json(path)
    data = document['data']
    if (document.get('schema') != SCHEMA or not SHA256.fullmatch(document['workbook_sha256'])
            or document['data_sha256'] != checksum(data)
            or data['layout_version'] not in (BUSINESS_REVIEW_LAYOUT, RECORD_LAYOUT, BUYER_LAYOUT)):
        raise ValueError(f'历史快照版本或完整性校验失败：{path}')
    current = data['layout_version'] >= RECORD_LAYOUT
    if current and (type(data['last_batch']) is not int or data['last_batch'] < 0):
        raise ValueError('历史快照的录入批次序号无效')
    sources, records = set(), set()
    members = {}
    for entry in data['files']:
        source = entry['id']
        if not re.fullmatch(r'SRC-\d{3,}', source) or source in sources:
            raise ValueError('历史快照包含重复或无效的来源编号')
        sources.add(source)
        if batch := entry.get('incremental_batch'):
            relative = PurePosixPath(entry['path'])
            if (not re.fullmatch(r'\d{8}-\d{6}-[a-f0-9]{8}', batch) or relative.is_absolute()
                    or '..' in relative.parts or chr(92) in entry['path']):
                raise ValueError(f'{source} 的补录批次或原始文件路径无效')
        for value in ('sha256', 'original_sha256'):
            if entry.get(value) and not SHA256.fullmatch(entry[value]):
                raise ValueError(f'{source} 的 SHA-256 无效')
        if relative := entry.get('evidence'):
            path_parts = PurePosixPath(relative)
            if path_parts.is_absolute() or '..' in path_parts.parts or chr(92) in relative:
                raise ValueError(f'{source} 的证据路径无效')
        if entry.get('kind') in PARSE_KINDS:
            if current and (
                    'record_duplicates' not in entry
                    or ('batch_number' in entry and (type(entry['batch_number']) is not int
                        or not 1 <= entry['batch_number'] <= data['last_batch']))):
                raise ValueError(f'{source} 的记录批次或重复信息无效')
            identities = entry['identities']
            if len(identities) != (1 if entry['kind'] == 'invoice' else len(entry['orders'] or [None])):
                raise ValueError(f'{source} 的历史记录数与身份信息不符')
            pattern = {'invoice': f'INV-{source[4:]}', 'screenshot': rf'IMG-{source[4:]}-\d{{2,}}',
                       'nonstandard': r'NSR-\d{3,}'}[entry['kind']]
            for position, (identifier, key) in enumerate(identities, 1):
                if not re.fullmatch(pattern, identifier) or identifier in records:
                    raise ValueError(f'{source} 的历史记录编号重复或无效')
                if key is not None and (not isinstance(key, str) or not SHA256.fullmatch(key.split(':', 1)[0])):
                    raise ValueError(f'{identifier} 的行匹配键无效')
                records.add(identifier)
                if duplicate := entry.get('record_duplicates', {}).get(str(position)):
                    if (type(duplicate.get('include')) is not bool or
                            not (duplicate.get('group') or duplicate.get('issue'))):
                        raise ValueError(f'{identifier} 的重复记录信息无效')
                    if group := duplicate.get('group'):
                        members[identifier] = (group, source)
            if current and entry['record_duplicates'].keys() - {str(i) for i in range(1, len(identities) + 1)}:
                raise ValueError(f'{source} 的重复记录序号无效')
    if current:
        last_group = data.get('last_record_group')
        if type(last_group) is not int or last_group < 0:
            raise ValueError('历史快照的重复记录组序号无效')
        groups = set()
        assigned = set()
        for group in data['record_groups']:
            identifier, rows = group['id'], group['members']
            origins = [members.get(row, (None, None)) for row in rows]
            if (not re.fullmatch(r'DUP-\d{3,}', identifier) or not 1 <= int(identifier[4:]) <= last_group
                    or identifier in groups
                    or group['record_count'] != len(rows) or len(rows) < 2 or assigned.intersection(rows)
                    or any(key != identifier for key, _ in origins)
                    or len({source for _, source in origins}) != len(rows)):
                raise ValueError(f'{identifier} 的历史重复组成员无效')
            assigned.update(rows)
            groups.add(identifier)
        if assigned != members.keys():
            raise ValueError('历史快照缺少重复记录组成员')
    return document


def write_snapshot(folder, result, workbook_hash):
    path = folder / SNAPSHOT
    expected = make_snapshot(result, workbook_hash)
    save_json(path, expected)
    if read_snapshot(path) != expected:
        raise ValueError('已写入的结构化快照与本次结果不符')
