"""Recover and cross-check the old business records without reading original inputs."""

from collections import defaultdict
import re
from zipfile import BadZipFile, ZipFile
from xml.etree import ElementTree

from business import BUSINESS_TYPE, IMAGE_KINDS
from invoice import digest, duplicate_groups, row_count, safe_evidence, sheet_notes, sheet_relationships, verify_groups
from invoice_data import SNAPSHOT, read_snapshot
from workbook import (
    BATCH_NUMBER, BUSINESS_REVIEW_LAYOUT, BUYER_BASELINE, BUYER_LAYOUT, DUPLICATE_ISSUE, EDITABLE, INCLUDE, RECORD_GROUP,
    RECORD_LAYOUT, REPEAT, ROW_KEY, UNKNOWN_BATCH, canonical_data, file_flags,
)
from workbook_history import Workbook


def validate_history(book, result, output):
    current = book.source_records(output)
    expected = canonical_data(result)
    for kind, rows in expected['records'].items():
        existing = {record['cells']['记录编号']: record for record in current[kind]}
        if len(existing) != len(rows):
            raise ValueError(f'完成表和历史快照的 {kind} 记录数量不符')
        for record in rows:
            cells = record['cells']
            identifier = cells['记录编号']
            old = existing.get(identifier)
            if (old is None or old['source_id'] != record['entry']['id']
                    or old['evidence'] != record['source']['path']):
                raise ValueError(f'完成表记录 {identifier} 的来源与历史快照不符')
            immutable = [ROW_KEY, *EDITABLE[kind].values()]
            if kind == 'invoice' and result['layout_version'] < BUYER_LAYOUT:
                immutable.remove(BUYER_BASELINE)
            if result['layout_version'] >= RECORD_LAYOUT:
                immutable += [BATCH_NUMBER, RECORD_GROUP, DUPLICATE_ISSUE]
            if kind in IMAGE_KINDS:
                immutable += ['来源文件编号', '订单拆分状态']
            for field in immutable:
                expected_value = cells[field]
                actual = old['cells'][field]
                if isinstance(expected_value, bool):
                    actual = actual == '1'
                if actual != expected_value:
                    raise ValueError(f'完成表记录 {identifier} 的 {field} 与历史快照不符')
    unclassified = book.sheets['unclassified']
    actual_paths = {identifier: unclassified.evidence(index) for index, identifier in unclassified.records.items()}
    stored_paths = {entry['id']: entry.get('evidence', '') for entry in result['files'] if entry.get('kind') == 'unclassified'}
    if actual_paths != stored_paths:
        raise ValueError('完成表和历史快照的待分类记录或链接不符')
    expected_flags = [(None if entry.get('evidence') else entry['id'], list(file_flags(entry)))
                      for entry in result['files']]
    if [(identity, flags) for identity, flags, _ in book.file_history()] != expected_flags:
        raise ValueError('完成表中的历史来源数量或异常统计与快照不符')
    for entry in result['files']:
        if entry.get('kind') is None:
            continue
        if not entry.get('evidence') or entry.get('copy_failed'):
            raise ValueError(f"历史来源 {entry['id']} 缺少已归档证据，无法补录")
        path = safe_evidence(output, entry['evidence'])
        if not entry.get('original_sha256') or digest(path) != entry['original_sha256']:
            raise ValueError(f"历史来源 {entry['id']} 的证据 SHA-256 无法核对")


def recover_issue_notes(book, workbook):
    remarks = {}
    with ZipFile(workbook) as archive:
        for kind in EDITABLE:
            sheet = book.sheets[kind]
            relationships = sheet_relationships(archive, sheet.part)
            notes = sheet_notes(archive, sheet.part, relationships, with_authors=True)
            for index, identifier in sheet.records.items():
                for field in ('源文件', REPEAT):
                    if comment := notes.get(sheet.columns[field] + str(index)):
                        if comment['author'] == '发票整理':
                            remarks.setdefault(identifier, []).append(comment['text'])
    return remarks


def recovered_groups(sources):
    groups = defaultdict(list)
    for entry in sources:
        if group := entry.get('group'):
            groups[group].append(entry)
    # The exact pre-migration reasons are retained in Notes. Derived grouping is recomputed on publication.
    return [{'id': name, 'kind': 'invoice' if entries[0]['kind'] == 'invoice' else 'screenshot',
             'sources': [entry['path'] for entry in entries], 'record_count': sum(map(row_count, entries)),
             'conflict_reasons': []} for name, entries in groups.items()]


def recover_history(book, workbook, output, full_input, evidence_dir, evidence_kinds):
    records = book.source_records(output)
    remarks = recover_issue_notes(book, workbook)
    sources, image_rows = {}, defaultdict(list)
    current = BATCH_NUMBER in book.sheets['invoice'].columns
    record_groups = {}

    def recover_record(entry, position, cells):
        if not current:
            return
        batch = cells[BATCH_NUMBER]
        match = re.fullmatch(r'第([1-9]\d*)批', batch or '')
        if not match and batch != UNKNOWN_BATCH:
            raise ValueError('历史完成表的录入批次无效')
        if match:
            number = int(match[1])
            if entry.setdefault('batch_number', number) != number:
                raise ValueError(f"{entry['id']} 的录入批次不一致")
        include = cells[EDITABLE[entry['kind']][INCLUDE]] == '1'
        group, issue = cells[RECORD_GROUP], cells[DUPLICATE_ISSUE]
        overrides = entry.setdefault('record_duplicates', {})
        if group or issue:
            item = overrides[str(position)] = {'include': include}
            if issue:
                item['issue'] = issue
            if group:
                item['group'] = group
                record = record_groups.setdefault(group, {'id': group, 'members': [], 'sources': [],
                    'kind': 'invoice' if entry['kind'] == 'invoice' else 'screenshot', 'conflict_reasons': []})
                record['members'].append(cells['记录编号'])
                record['sources'].append(entry['id'])
        elif include != (entry['kind'] != 'nonstandard'):
            entry.setdefault('edits', {})[str(position)] = {
                'values': {INCLUDE: include}, 'baselines': {INCLUDE: include},
            }

    for kind, rows in records.items():
        fields = EDITABLE[kind]
        for record in rows:
            cells = record['cells']
            identity = record['source_id']
            identifier = cells['记录编号']
            path = record['evidence']
            entry = sources.setdefault(identity, {'id': identity, 'kind': kind, 'evidence': path,
                                                  'identities': [], 'issues': []})
            if (entry['kind'], entry['evidence']) != (kind, path) or not cells[ROW_KEY]:
                raise ValueError(f'旧版记录 {identifier} 的来源或原始行匹配键不可恢复')
            for note in remarks.get(identifier, []):
                entry['issues'].extend(line for line in note.splitlines()
                                       if line and not line.startswith('来源文件编号 '))
            if not current:
                if match := re.fullmatch(r'重复(?:组|冲突) (DUP-\d+)', cells.get(REPEAT) or ''):
                    entry['group'] = match[1]
            if kind == 'invoice':
                entry.update(number=cells[fields['发票号码']], items=(cells[fields['项目名称']] or '').split('\n') or None,
                             amount=cells[fields['价税合计（小写）']], business_type=cells[fields[BUSINESS_TYPE]])
                if BUYER_BASELINE in cells:
                    entry['buyer'] = cells[BUYER_BASELINE]
                entry['identities'] = [[identifier, cells[ROW_KEY]]]
                recover_record(entry, 1, cells)
            else:
                match = re.fullmatch(r'(?:IMG-\d+-|NSR-)(\d+)', identifier)
                if match is None:
                    raise ValueError(f'旧版记录 {identifier} 的订单序号不可恢复')
                image_rows[identity].append((int(match[1]), record))
    for identity, rows in image_rows.items():
        entry = sources[identity]
        fields = EDITABLE[entry['kind']]
        orders = []
        for position, (_, record) in enumerate(sorted(rows, key=lambda row: row[0]), 1):
            cells = record['cells']
            recover_record(entry, position, cells)
            entry.setdefault('platform', cells[fields['平台名称']])
            entry.setdefault('business_type', cells[fields[BUSINESS_TYPE]])
            if entry['platform'] != cells[fields['平台名称']]:
                raise ValueError(f'旧版图片 {identity} 的原始平台不一致')
            identifier, key = cells['记录编号'], cells[ROW_KEY]
            entry['identities'].append([identifier, key])
            boundary = key.split(':boundary:', 1)[-1] if ':boundary:' in key else None
            orders.append(None if cells['订单拆分状态'] == '待人工拆分' else {
                'amount': cells[fields['实际支付金额']], 'merchant': cells[fields['店铺名称']],
                'products': (cells[fields['商品名称']] or '').split('\n') or None,
                'reason': None, 'boundary': boundary, 'business_type': cells[fields[BUSINESS_TYPE]],
                'remark': cells[fields['备注']],
            })
        entry['orders'] = orders if any(orders) else None
        if entry['kind'] == 'nonstandard':
            entry['first_record'] = min(sequence for sequence, _ in rows)
    unclassified = book.sheets['unclassified']
    for index, identity in unclassified.records.items():
        if identity in sources:
            raise ValueError('旧版待分类来源编号与业务记录冲突')
        sources[identity] = {'id': identity, 'kind': 'unclassified', 'evidence': unclassified.evidence(index),
                             'issues': unclassified.get(index, '异常原因').split('\n')}

    history = book.file_history()
    ordered = [f'SRC-{index:03}' for index in range(1, len(history) + 1)]
    if set(ordered) != sources.keys():
        raise ValueError('旧版工作簿缺少可恢复的来源信息，无法恢复全部历史数据')
    files = [sources[identity] for identity in ordered]
    for entry, (missing, flags, fingerprint) in zip(files, history):
        if missing or not entry['evidence'] or flags[3] or flags[4]:
            raise ValueError(f"旧版来源 {entry['id']} 缺少证据信息，无法可靠迁移")
        evidence = safe_evidence(output, entry['evidence'])
        sha = digest(evidence)
        if fingerprint and fingerprint != f"{entry['id']}:{sha}":
            raise ValueError(f"旧版来源 {entry['id']} 的证据指纹与完成表不符")
        entry.update(path=evidence.name, ext=evidence.suffix.lower(), size=evidence.stat().st_size,
                     original_sha256=sha, recovered_from_evidence=True, issues=list(dict.fromkeys(entry['issues'])))
        if entry['kind'] in IMAGE_KINDS:
            entry['sha256'] = sha
        if flags[1] or flags[2]:
            entry['parse_failed'] = True
            if not any(note.startswith('解析失败:') for note in entry['issues']):
                entry['issues'].append('解析失败: 旧版完成表保留的异常记录')
        for order in entry.get('orders') or ():
            if order and order['amount'] is not None:
                order['amount'] = str(order['amount'])
        if entry.get('amount') is not None:
            entry['amount'] = str(entry['amount'])
    result = {'input': str(full_input), 'layout_version': BUSINESS_REVIEW_LAYOUT, 'files': files,
              'groups': recovered_groups(files), 'evidence_dir': evidence_dir, 'evidence_kinds': evidence_kinds}
    if current:
        for record in record_groups.values():
            record['sources'] = [sources[source]['path'] for source in record['sources']]
            record['record_count'] = len(record['members'])
        result.update(layout_version=BUYER_LAYOUT if BUYER_BASELINE in book.sheets['invoice'].columns else RECORD_LAYOUT,
                      groups=duplicate_groups(files),
                      last_batch=max((entry.get('batch_number', 0) for entry in files), default=0),
                      last_record_group=max((int(group[4:]) for group in record_groups), default=0),
                      record_groups=list(record_groups.values()))
    return result


def load_history(workbook, output, full_input, evidence_dir, evidence_kinds):
    try:
        book = Workbook(workbook.read_bytes())
        snapshot = output / SNAPSHOT
        if snapshot.exists() or snapshot.is_symlink():
            result = read_snapshot(safe_evidence(output, SNAPSHOT))['data']
            verify_groups(result)
        else:
            result = recover_history(book, workbook, output, full_input, evidence_dir, evidence_kinds)
        validate_history(book, result, output)
        return book, result
    except (AttributeError, BadZipFile, ElementTree.ParseError, IndexError, KeyError, TypeError, ValueError) as error:
        raise ValueError(f'无法从历史成果可靠恢复结构化数据，补录已停止：{error}') from error
