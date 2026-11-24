import argparse
from collections import Counter, defaultdict
from decimal import Decimal, InvalidOperation
import hashlib
import json
import os
from pathlib import Path
from posixpath import dirname, join, normpath
import re
import shutil
import sys
from tempfile import TemporaryDirectory
from xml.etree import ElementTree
from zipfile import BadZipFile, ZipFile


OUTPUT = '发票整理结果'
WORKBOOK = '发票汇总.xlsx'
PARSE_KINDS = frozenset({'screenshot', 'invoice'})
EVIDENCE = {'screenshot': '图片截图', 'invoice': '标准发票', 'unclassified': '待分类'}
IMAGES = {'.png', '.jpg', '.jpeg', '.webp', '.bmp', '.gif', '.tif', '.tiff',
          '.heic', '.heif', '.avif'}


def read_json(path):
    def unique_keys(pairs):
        result = {}
        for key, value in pairs:
            if key in result:
                raise ValueError(f'JSON 键重复: {key}')
            result[key] = value
        return result

    return json.loads(path.read_text(encoding='utf-8-sig'), object_pairs_hook=unique_keys)


def save_json(path, data):
    temporary = path.with_suffix('.tmp')
    temporary.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding='utf-8')
    temporary.replace(path)


def digest(path):
    with path.open('rb') as source:
        return hashlib.file_digest(source, 'sha256').hexdigest()


def is_redirect(path):
    info = path.lstat()
    return path.is_symlink() or bool(getattr(info, 'st_file_attributes', 0) & 0x400)


def safe_evidence(root, relative):
    target = root / relative
    if target.resolve() != target.absolute() or not target.resolve().is_relative_to(root):
        raise ValueError(f'证据路径超出本次输出范围或经过链接: {relative}')
    if not target.is_file() or is_redirect(target):
        raise ValueError(f'证据文件不存在或无法作为普通文件访问: {relative}')
    with target.open('rb') as stream:
        stream.read(1)
    return target


def input_file(source, entry):
    path = source / entry['path']
    if path.resolve() != path or is_redirect(path) or not path.is_file():
        raise ValueError('输入文件路径已变更')
    info = path.stat()
    if (info.st_size, info.st_mtime_ns) != (entry['size'], entry['mtime_ns']):
        raise ValueError('输入文件自扫描后已变更')
    return path


def scan(args):
    source = args.input.resolve(strict=True)
    if not source.is_dir():
        raise ValueError('输入必须是目录')
    state = args.run.resolve()
    parent = args.output_parent or Path.cwd() / 'output' / state.name
    output = parent.resolve() / OUTPUT
    if (state.is_relative_to(source) or output.is_relative_to(source)
            or state.is_relative_to(output) or output.is_relative_to(state)):
        raise ValueError('输入、运行状态和结果目录须各自独立')
    if state.exists() or state.is_symlink() or output.exists() or output.is_symlink():
        raise ValueError('运行目录或结果目录已存在，请使用新的运行目录或输出父目录')

    def collect(folder):
        try:
            entries = sorted(folder.iterdir(), key=lambda path: (path.name.casefold(), path.name))
        except OSError as error:
            yield {'path': folder.relative_to(source).as_posix(), 'issue': str(error)}
            return
        for path in entries:
            relative = path.relative_to(source).as_posix()
            try:
                if is_redirect(path):
                    yield {'path': relative, 'issue': '符号链接或重解析点，未跟随'}
                elif path.is_dir():
                    yield from collect(path)
                else:
                    ext = path.suffix.lower()
                    info = path.stat()
                    entry = {'path': relative, 'ext': ext, 'size': info.st_size,
                             'mtime_ns': info.st_mtime_ns}
                    if not path.is_file() or ext not in IMAGES | {'.pdf'}:
                        entry['issue'] = '不支持的文件类型'
                        entry['unsupported'] = True
                    if path.is_file():
                        try:
                            entry['original_sha256'] = digest(path)
                        except OSError as error:
                            entry['integrity_issue'] = f'无法读取原件内容进行校验: {error}'
                    yield entry
            except OSError as error:
                yield {'path': relative, 'issue': str(error)}

    files = list(collect(source))
    for index, entry in enumerate(files, 1):
        entry.update(id=f'SRC-{index:03}', candidate='issue' not in entry)
    manifest = {'input': str(source), 'output': str(output), 'files': files}
    state.mkdir(parents=True, exist_ok=False)
    save_json(state / 'manifest.json', manifest)
    return manifest


def checked_mapping(path, expected):
    records = read_json(path)
    if not isinstance(records, dict):
        raise ValueError('输入 JSON 必须是以 ID 为键的对象')
    extra = records.keys() - expected
    if extra:
        raise ValueError(f'JSON 含有不适用的来源 ID: {sorted(extra)}')
    return records


def required(record, field):
    if field not in record:
        raise ValueError(f'缺少必要字段: {field}')
    return record[field]


def label(value, field):
    if value is None:
        return None
    if not isinstance(value, str):
        raise ValueError(f'数据类型不正确: {field} 必须是字符串或 null')
    text = value.strip()
    if not text or len(text) > 32767:
        raise ValueError(f'单文件数据验证失败: {field} 必须是 Excel 可容纳的非空字符串')
    return text


def prepare(args):
    target = args.run / 'prepared.json'
    if target.exists():
        return read_json(target)
    manifest = read_json(args.run / 'manifest.json')
    entries = [entry for entry in manifest['files'] if entry['candidate']]
    classes = checked_mapping(args.classification, {entry['id'] for entry in entries})
    for entry in entries:
        record = classes.get(entry['id'])
        allowed = {'invoice', 'unclassified'}
        if entry['ext'] in IMAGES:
            allowed.add('screenshot')
        try:
            if entry['id'] not in classes:
                raise ValueError('未返回分类结果')
            if not isinstance(record, dict):
                raise ValueError('分类结果的数据类型不正确')
            kind = required(record, 'kind')
            if not isinstance(kind, str) or kind not in allowed:
                raise ValueError('分类不适用于该文件格式')
            if kind == 'unclassified':
                entry['issue'] = label(record.get('reason'), 'reason') or '无法判断文件类型'
            entry['kind'] = kind
        except ValueError as error:
            entry.update(kind='unclassified', issue=str(error))

    source = Path(manifest['input'])
    for entry in entries:
        if entry['kind'] == 'screenshot':
            try:
                original = input_file(source, entry)
                entry['sha256'] = entry.get('original_sha256') or digest(original)
            except (ValueError, OSError) as error:
                entry['issue'] = f'截图哈希失败: {error}'
    save_json(target, manifest)
    return manifest


def amount(value):
    if value is None:
        return None
    if isinstance(value, bool) or not isinstance(value, (str, int, float)):
        raise ValueError('数据类型不正确: 金额必须是十进制数字或 null')
    try:
        number = Decimal(str(value))
        if (not number.is_finite() or abs(number) >= 10 ** 13
                or number != number.quantize(Decimal('0.01'))):
            raise ValueError('金额格式无法验证: 超出 Excel 可精确表示的分位范围')
    except InvalidOperation as error:
        raise ValueError('金额格式无法验证: 无法转换为十进制数值') from error
    return format((number or Decimal(0)).quantize(Decimal('0.01')), 'f')


def parse_failure(entry, reason):
    entry['parse_failed'] = True
    entry['issues'].append(f'解析失败: {reason}')


def optional_order_name(value):
    return (value.strip()[:32767] or None) if isinstance(value, str) else None


def parse_order(entry, order, index):
    try:
        if not isinstance(order, dict):
            raise ValueError('订单结构无法解析: 订单必须是对象')
        boundary = label(order.get('boundary'), 'boundary')
        reason = label(order.get('reason'), 'reason')
    except ValueError as error:
        parse_failure(entry, f'订单 {index}: {error}')
        return None
    try:
        paid = amount(required(order, 'amount'))
    except ValueError as error:
        parse_failure(entry, f'订单 {index}: {error}')
        # A known boundary still supports one order row, without a guessed amount.
        if not boundary:
            return None
        paid, reason = None, str(error)
    else:
        if paid is None or reason:
            entry['issues'].append(f"订单 {index}: {reason or '金额待人工核实'}")
    products = order.get('products')
    if not isinstance(products, list):
        products = []
    names = [name for value in products if (name := optional_order_name(value))]
    return {'amount': paid, 'boundary': boundary, 'reason': reason,
            'merchant': optional_order_name(order.get('merchant')), 'products': names or None}


def parse_screenshot(entry, record):
    try:
        reason = label(record.get('reason'), 'reason')
        if reason:
            entry['issues'].append(reason)
        entry['platform'] = label(required(record, 'platform'), 'platform') or '待识别平台'
    except ValueError as error:
        parse_failure(entry, error)
    orders = required(record, 'orders')
    if orders is None:
        return
    if not isinstance(orders, list) or not orders:
        raise ValueError('订单结构无法解析: orders 必须为非空列表或 null')
    entry['orders'] = [None if order is None else parse_order(entry, order, index)
                       for index, order in enumerate(orders, 1)]
    if not any(entry['orders']):
        entry['orders'] = None


def parse_invoice(entry, record):
    reason = label(record.get('reason'), 'reason')
    number = label(required(record, 'number'), '发票号码')
    items = required(record, 'items')
    if items is not None:
        if not isinstance(items, list):
            raise ValueError('数据类型不正确: items 必须是项目名称列表或 null')
        items = [label(item, '项目名称') for item in items]
        if not items or None in items or len('\n'.join(items)) > 32767:
            raise ValueError('单文件数据验证失败: items 必须是 Excel 可容纳的非空项目列表')
    total = amount(required(record, 'amount'))
    entry.update(number=number, items=items, amount=total)
    if reason:
        entry['issues'].append(reason)
    for key, field in [('number', '发票号码'), ('items', '项目名称'), ('amount', '价税合计')]:
        if entry[key] is None:
            entry['issues'].append(f'{field}待人工核实')


def parse_record(entry, payload):
    screenshot = entry['kind'] == 'screenshot'
    if screenshot:
        entry.update(platform='待识别平台', orders=None)
    else:
        entry.update(number=None, items=None, amount=None)
    try:
        if entry['id'] not in payload:
            raise ValueError('Agent 未返回解析结果')
        record = payload[entry['id']]
        if not isinstance(record, dict):
            raise ValueError('数据类型不正确: 解析结果必须是对象')
        if screenshot:
            parse_screenshot(entry, record)
        else:
            parse_invoice(entry, record)
    except ValueError as error:
        parse_failure(entry, error)
    if screenshot:
        if entry.get('parse_failed'):
            entry['platform'] = '待识别平台'
        if entry['platform'] == '待识别平台':
            entry['issues'].append('平台待识别')
        if None in (entry['orders'] or [None]):
            entry['issues'].append('截图内容待人工拆分')


def archive(manifest, staging):
    counters = Counter()
    names = Counter(Path(entry['path']).name.casefold()
                    for entry in manifest['files'] if entry.get('kind') == 'invoice')
    for folder in EVIDENCE.values():
        (staging / '证据文件' / folder).mkdir(parents=True)
    for entry in manifest['files']:
        kind = entry.get('kind')
        if kind not in EVIDENCE:
            continue
        name = Path(entry['path']).name
        folder = Path('证据文件', EVIDENCE[kind])
        if kind == 'screenshot':
            platform = re.sub(r'[\x00-\x1f<>:"/\\|?*]', '_', entry['platform'])[:80].rstrip(' .')
            platform = platform or '待识别平台'
            counters[platform.casefold()] += 1
            name = f"{platform}_{counters[platform.casefold()]:03}{Path(name).suffix}"
        elif kind == 'unclassified' or names[name.casefold()] > 1:
            folder /= entry['id']
        destination = staging / folder / name
        try:
            original = input_file(Path(manifest['input']), entry)
            destination.parent.mkdir(parents=True, exist_ok=True)
            with original.open('rb') as source, destination.open('xb') as target:
                try:
                    shutil.copyfileobj(source, target)
                    input_file(Path(manifest['input']), entry)
                except (ValueError, OSError):
                    target.close()
                    destination.unlink()
                    raise
            entry['evidence'] = (folder / name).as_posix()
        except (ValueError, OSError) as error:
            entry['copy_failed'] = True
            entry['issues'].append(f'证据复制失败: {error}')


def conflict_reasons(kind, members, *, legacy=False):
    if kind == 'invoice':
        fields = {'items': '项目名称不一致', 'amount': '价税合计金额不一致'}
        return [reason for field, reason in fields.items()
                if any(member[field] != members[0][field] for member in members[1:])]

    platforms = {member['platform'] for member in members} - {'待识别平台'}
    reasons = ['平台识别不一致'] if len(platforms) > 1 else []
    orders = [member['orders'] for member in members]
    if any(member.get('parse_failed') for member in members):
        return [*reasons, '组内截图解析失败，待人工核实']
    counts = {None if rows is None else len(rows) for rows in orders}
    if len(counts) > 1:
        return [*reasons, '订单数量或拆分状态不一致']
    if orders[0] is None and legacy:
        return reasons
    if any(None in (rows or [None]) for rows in orders):
        return [*reasons, '组内截图无法确认订单拆分，待人工核实']
    if any([row['boundary'] for row in rows] != [row['boundary'] for row in orders[0]]
           for rows in orders[1:]):
        reasons.append('订单拆分边界不一致')
    if any([row['amount'] for row in rows] != [row['amount'] for row in orders[0]]
           for rows in orders[1:]):
        reasons.append('对应订单实付金额不一致')
    return reasons


def row_count(entry):
    return len(entry.get('orders') or [None])


def duplicate_partitions(files):
    partitions = defaultdict(list)
    for entry in files:
        kind = entry.get('kind')
        if kind in PARSE_KINDS and (key := entry.get('sha256' if kind == 'screenshot' else 'number')):
            partitions[(kind, key)].append(entry)
    return [members for members in partitions.values() if len(members) > 1]


def duplicate_groups(files):
    groups = []
    for members in duplicate_partitions(files):
        kind = members[0]['kind']
        reasons = conflict_reasons(kind, members)
        representative = None if reasons else next(
            (member for member in members if member.get('evidence')), members[0])
        group_id = f'DUP-{len(groups) + 1:03}'
        extras = [member for member in members if member is not representative]
        can_remove = not reasons and all(member.get('evidence') for member in members)
        for member in members:
            member.update(group=group_id, representative=member is representative)
            if reasons:
                member['issues'].extend(reasons)
        groups.append({
            'id': group_id, 'kind': kind, 'sources': [member['path'] for member in members],
            'record_count': sum(map(row_count, members)), 'conflict_reasons': reasons,
            'representative': representative['id'] if representative else None,
            'removable_records': sum(map(row_count, extras)) if can_remove else 0,
            'removable_evidence': len(extras) if can_remove else 0,
        })
    return groups


def report(result):
    from workbook import INVOICE_SUMMARY_LAYOUT, file_counts

    files = result['files']
    kept = [entry for entry in files if not entry.get('removed')]
    included = [order for entry in kept if entry.get('representative', True)
                for order in (entry.get('orders') or []) if order is not None]
    current = result.get('layout_version', 1) >= INVOICE_SUMMARY_LAYOUT
    invoice_numbers = {entry['number'] for entry in kept if entry.get('number')
                       and (not current or entry.get('representative', True))}
    return {
        'workbook': str(Path(result['output']) / WORKBOOK),
        'phase': result['phase'],
        'deduplication': result.get('decision'),
        'source_count': len(files),
        **file_counts(files),
        'screenshot_rows': sum(row_count(entry) for entry in kept if entry.get('kind') == 'screenshot'),
        'counted_orders': len(included),
        'invoice_rows': sum(entry.get('kind') == 'invoice' for entry in kept),
        'unique_invoice_numbers': len(invoice_numbers),
        'amounts_to_review': sum(order['amount'] is None for order in included),
        'substitution_status_unselected': len(included),
        'duplicate_groups': result['groups'],
        'files': [
            {'id': entry['id'], 'source': entry['path'], 'kind': entry.get('kind'),
             'status': file_status(entry),
             'issues': entry['issues'],
             'evidence': None if entry.get('removed') else entry.get('evidence')}
            for entry in files
        ],
    }


def file_status(entry):
    if entry.get('removed'):
        return '已去重'
    if entry.get('copy_failed'):
        return '证据复制失败'
    if entry.get('evidence_failed'):
        return '证据不可用'
    if entry.get('unsupported', entry.get('issue') == '不支持的文件类型'):
        return '不支持格式'
    if entry.get('kind') == 'unclassified':
        return '待人工分类'
    if entry.get('parse_failed'):
        return '解析失败'
    if entry['issues']:
        return '待核实' if entry.get('evidence') else '处理异常'
    return '已处理'


MAIN_NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
REL_ID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'


def workbook_rows(doc, strings):
    rows = {}
    for row in doc.findall(f'{MAIN_NS}sheetData/{MAIN_NS}row'):
        cells = {}
        for cell in row.findall(f'{MAIN_NS}c'):
            value = cell.findtext(f'{MAIN_NS}v')
            if cell.get('t') == 's':
                value = strings[int(value)]
            elif cell.get('t') == 'inlineStr':
                value = ''.join(text.text or '' for text in cell.iter(f'{MAIN_NS}t'))
            if value and '_x' in value:
                value = re.sub(r'_x([0-9a-fA-F]{4})_', lambda match: chr(int(match[1], 16)), value)
            cells[cell.attrib['r'].rstrip('0123456789')] = value or None
        rows[row.attrib['r']] = cells
    return rows


def relationship_part(archive, sheet, relationships, reference, kind):
    target = relationships[reference]
    if not target['Type'].endswith('/' + kind) or target.get('TargetMode') == 'External':
        raise ValueError(f'Excel 的 {kind} 部件关系不正确')
    path = target['Target']
    return ElementTree.fromstring(archive.read(
        path.lstrip('/') if path.startswith('/') else normpath(join(dirname(sheet), path))))


def shared_strings(archive):
    if 'xl/sharedStrings.xml' not in archive.namelist():
        return []
    doc = ElementTree.fromstring(archive.read('xl/sharedStrings.xml'))
    return [''.join(t.text or '' for t in item.iter(f'{MAIN_NS}t')) for item in doc]


def sheet_relationships(archive, sheet):
    rel_path = join(dirname(sheet), '_rels', sheet.rsplit('/', 1)[-1] + '.rels')
    return {item.attrib['Id']: item.attrib for item in ElementTree.fromstring(archive.read(rel_path))}


def sheet_notes(archive, sheet, relationships):
    notes = {}
    for ref, relationship in relationships.items():
        if relationship['Type'].endswith('/comments'):
            comments = relationship_part(archive, sheet, relationships, ref, 'comments')
            notes.update((comment.attrib['ref'], ''.join(t.text or '' for t in comment.iter(f'{MAIN_NS}t')))
                         for comment in comments.iter(f'{MAIN_NS}comment'))
    return notes


def checkbox_styles(archive):
    feature_ns = '{http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag}'
    part = 'xl/featurePropertyBag/featurePropertyBag.xml'
    if part not in archive.namelist():
        return set()
    bags = list(ElementTree.fromstring(archive.read(part)))
    mapper = next((bag for bag in bags if bag.get('type') == 'XFComplements'), None)
    if mapper is None:
        return set()
    mapped = mapper.findall(f'{feature_ns}a/{feature_ns}bagId')
    complements = set()
    for index, ref in enumerate(mapped):
        controls = bags[int(ref.text)].find(f'{feature_ns}bagId[@k="XFControls"]')
        if controls is not None:
            control = bags[int(controls.text)].find(f'{feature_ns}bagId[@k="CellControl"]')
            if control is not None and bags[int(control.text)].get('type') == 'Checkbox':
                complements.add(index)
    styles = ElementTree.fromstring(archive.read('xl/styles.xml'))
    result = set()
    for index, style in enumerate(styles.find(f'{MAIN_NS}cellXfs')):
        complement = style.find(f'{MAIN_NS}extLst/{MAIN_NS}ext/{feature_ns}xfComplement')
        if complement is not None and int(complement.attrib['i']) in complements:
            result.add(str(index))
    return result


def previous_invoice_edits(path, files):
    from workbook import INVOICE_BASELINE, INVOICE_CHECKBOX, INVOICE_SOURCE, invoice_source_key

    entries = {key: entry for entry in files if entry.get('kind') == 'invoice'
               if (key := invoice_source_key(entry))}
    with ZipFile(path) as archive:
        workbook = ElementTree.fromstring(archive.read('xl/workbook.xml'))
        sheet = next((sheet for sheet in workbook.findall(f'{MAIN_NS}sheets/{MAIN_NS}sheet')
                      if sheet.get('name') == '标准发票明细'), None)
        if sheet is None:
            raise ValueError('前次工作簿缺少标准发票明细')
        relationships = sheet_relationships(archive, 'xl/workbook.xml')
        ref = sheet.attrib[REL_ID]
        doc = relationship_part(archive, 'xl/workbook.xml', relationships, ref, 'worksheet')
        target = relationships[ref]['Target']
        sheet_path = target.lstrip('/') if target.startswith('/') else normpath(join('xl', target))
        rows = workbook_rows(doc, shared_strings(archive))
        columns = {name: col for col, name in rows.pop('1', {}).items()}
        if INVOICE_CHECKBOX not in columns and INVOICE_SOURCE not in columns:
            return  # A workbook created before the checkbox feature has no values to inherit.
        if not {INVOICE_CHECKBOX, INVOICE_SOURCE, INVOICE_BASELINE, '记录编号'} <= columns.keys():
            raise ValueError('前次工作簿缺少用于匹配替票选择的字段')
        styles = checkbox_styles(archive)
        cells = {cell.attrib['r']: cell for cell in doc.iter(f'{MAIN_NS}c')}
        notes = sheet_notes(archive, sheet_path, sheet_relationships(archive, sheet_path))
        seen = set()
        for index, row in rows.items():
            key = row.get(columns[INVOICE_SOURCE])
            if key not in entries:
                continue
            if key in seen or not row.get(columns['记录编号']):
                raise ValueError('前次工作簿有重复或不完整的发票来源匹配记录')
            seen.add(key)
            address = columns[INVOICE_CHECKBOX] + index
            checkbox = cells.get(address)
            checked = row.get(columns[INVOICE_CHECKBOX])
            if (checkbox is None or checkbox.get('t') != 'b' or checkbox.get('s') not in styles
                    or checkbox.find(f'{MAIN_NS}f') is not None or checked not in ('0', '1')):
                raise ValueError(f'前次工作簿 {address} 缺少有效的 Boolean 复选框')
            edit = {'value': checked == '1'}
            if notes.get(address):
                edit['note'] = notes[address]
            entries[key]['replacement_edit'] = edit


def verify_detail(archive, sheet, doc, rows, headers, kind, group_conflicts, expected):
    from workbook import (
        INVOICE_BASELINE, INVOICE_CHECKBOX, INVOICE_SOURCE, SCREEN_ORDER_NAMES, STATES, evidence_link_target,
        invoice_replacement, invoice_source_key, screenshot_order_names,
    )
    from xlsxwriter.utility import xl_col_to_name

    header = rows.pop('1', {})
    columns = {name: xl_col_to_name(index) for index, name in enumerate(headers)}
    if [header.get(column) for column in columns.values()] != list(headers):
        raise ValueError(f'{kind} 的工作表字段不符合 Excel 设计')
    table_ref = doc.find(f'{MAIN_NS}tableParts/{MAIN_NS}tablePart')
    if table_ref is None:
        raise ValueError(f'{kind} 缺少 Excel 表格')
    relationships = sheet_relationships(archive, sheet)
    table = relationship_part(archive, sheet, relationships, table_ref.attrib[REL_ID], 'table')
    if table.find(f'{MAIN_NS}autoFilter') is None:
        raise ValueError(f'{kind} 缺少 Excel 表格筛选')
    pane = doc.find(f'{MAIN_NS}sheetViews/{MAIN_NS}sheetView/{MAIN_NS}pane')
    if pane is None or pane.get('state') != 'frozen' or pane.get('ySplit') != '1':
        raise ValueError(f'{kind} 上未冻结首行')
    if kind in PARSE_KINDS and not doc.findall(f'{MAIN_NS}conditionalFormatting/{MAIN_NS}cfRule'):
        raise ValueError(f'{kind} 缺少条件格式规则')
    if kind == 'screenshot':
        validations = doc.findall(f'{MAIN_NS}dataValidations/{MAIN_NS}dataValidation')
        substitution_cell = columns['替票状态'] + '2'
        if not any(item.get('type') == 'list'
                   and (item.get('sqref') or '').split(':', 1)[0] == substitution_cell
                   and (item.findtext(f'{MAIN_NS}formula1') or '').strip('"').split(',') == list(STATES)
                   for item in validations):
            raise ValueError('替票状态下拉框缺失或选项不正确')

    notes = sheet_notes(archive, sheet, relationships)
    if INVOICE_CHECKBOX in columns:
        styles = checkbox_styles(archive)
        cells = {cell.attrib['r']: cell for cell in doc.iter(f'{MAIN_NS}c')}
    links = {}
    for link in doc.findall(f'{MAIN_NS}hyperlinks/{MAIN_NS}hyperlink'):
        relationship = relationships.get(link.get(REL_ID), {})
        if (link.get('location') or relationship.get('TargetMode') != 'External'
                or not relationship.get('Type', '').endswith('/hyperlink')):
            raise ValueError(f'{kind} 的证据链接必须指向外部文件路径')
        address = link.attrib['ref']
        if address in links:
            raise ValueError(f'单元格 {address} 有重复证据链接')
        links[address] = relationship['Target'].replace('\\', '/')

    record_col = columns['来源文件编号' if kind == 'unclassified' else '记录编号']
    data_rows = {row[record_col]: (index, row) for index, row in rows.items() if row.get(record_col)}
    if (data_rows.keys() != expected.keys()
            or len(data_rows) != sum(bool(row.get(record_col)) for row in rows.values())):
        raise ValueError(f'{kind} 的工作表记录与来源清单不符')
    expected_links = {}
    link_col = columns['源文件']
    for record_id, (entry, order) in expected.items():
        index, row = data_rows[record_id]
        conflict = entry.get('group') in group_conflicts
        address = link_col + index
        if entry.get('evidence'):
            expected_links[address] = evidence_link_target(entry['evidence'])
        elif row.get(link_col) != '证据不可用':
            raise ValueError(f'{record_id} 缺少证据异常状态')
        if kind == 'unclassified':
            if (row.get('E') != '待人工分类' or row.get('F') != '\n'.join(entry['issues'])[:32767]
                    or row.get('B') != Path(entry['path']).name
                    or row.get('C') != ('PDF' if entry['ext'] == '.pdf' else '图片')
                    or row.get('D') != (str(entry['size']) if entry.get('size') is not None else None)):
                raise ValueError(f'{record_id} 的待分类记录不完整')
            continue
        note_col = columns['重复处理结果'] if conflict else link_col
        text = notes.get(note_col + index, '')
        if (entry['issues'] and not text) or (entry.get('parse_failed') and '解析失败:' not in text):
            raise ValueError(f'{record_id} 缺少异常 Notes')
        if kind == 'screenshot':
            included = '待核实' if conflict else '是' if order and entry.get('representative', True) else '否'
            if (row.get(columns['统计计入']) != included
                    or row.get(columns['订单拆分状态']) != ('正常' if order else '待人工拆分')):
                raise ValueError(f'{record_id} 的订单状态或统计代表关系不符')
            if SCREEN_ORDER_NAMES[0] in columns:
                names = tuple(row.get(columns[name]) for name in SCREEN_ORDER_NAMES)
                if names != screenshot_order_names(order):
                    raise ValueError(f'{record_id} 的店铺或商品名称与解析结果不符')
        elif entry.get('parse_failed'):
            if row.get('E') != '待人工核实' or any(row.get(col) is not None for col in ('B', 'C', 'D')):
                raise ValueError(f'{record_id} 缺少发票解析失败占位记录')
        if kind == 'invoice' and INVOICE_CHECKBOX in columns:
            address = columns[INVOICE_CHECKBOX] + index
            checkbox = cells.get(address)
            baseline = cells.get(columns[INVOICE_BASELINE] + index)
            inclusion = cells.get(columns['统计计入'] + index)
            default, _, _ = invoice_replacement(entry)
            if (checkbox is None or checkbox.get('t') != 'b' or checkbox.get('s') not in styles
                    or checkbox.find(f'{MAIN_NS}f') is not None
                    or row.get(columns[INVOICE_CHECKBOX]) not in ('0', '1')
                    or baseline is None or baseline.get('t') != 'b'
                    or row.get(columns[INVOICE_BASELINE]) != str(int(default))
                    or row.get(columns[INVOICE_SOURCE]) != invoice_source_key(entry)):
                raise ValueError(f'{record_id} 的原生替票复选框或来源基准缺失')
            if (inclusion is None or inclusion.find(f'{MAIN_NS}f') is None
                    or row.get(columns['统计计入']) not in ('是', '否', '待核实')):
                raise ValueError(f'{record_id} 缺少自动计算的统计计入状态')
    if links != expected_links:
        raise ValueError(f'{kind} 的工作簿链接与对应证据副本不匹配')


def verify_workbook(workbook, evidence_root, result):
    from workbook import (
        FILE_METRICS, INVOICE_SUMMARY_LAYOUT, SHEET_NAMES, UNCLASSIFIED, file_counts, invoice_headers,
        invoice_id, screenshot_headers, screenshot_id,
    )

    layout_version = result.get('layout_version', 1)
    current = layout_version >= 2
    layout = SHEET_NAMES if current else SHEET_NAMES[:3]
    replacement_summary = layout_version >= INVOICE_SUMMARY_LAYOUT
    details = [('screenshot', screenshot_headers(layout_version)), ('invoice', invoice_headers(layout_version))]
    if current:
        details.append(('unclassified', UNCLASSIFIED))
    expected = {kind: {} for kind, _ in details}
    conflicts = {group['id'] for group in result['groups'] if group['conflict_reasons']}
    for entry in result['files']:
        kind = entry.get('kind')
        if kind not in expected or entry.get('removed'):
            continue
        if evidence := entry.get('evidence'):
            if entry.get('copy_failed') or entry.get('evidence_failed'):
                raise ValueError(f"{entry['id']} 的证据异常状态与链接矛盾")
            safe_evidence(evidence_root, evidence)
            if kind == 'unclassified' and evidence != Path(
                    '证据文件', EVIDENCE[kind], entry['id'], Path(entry['path']).name).as_posix():
                raise ValueError(f"{entry['id']} 的待分类归档路径有误")
        elif not (entry.get('copy_failed') or entry.get('evidence_failed')
                  or any(issue.startswith(('证据复制失败:', '证据无法验证:')) for issue in entry['issues'])):
            raise ValueError(f"{entry['id']} 缺少证据副本或异常说明")
        if kind == 'screenshot':
            expected[kind].update((screenshot_id(entry, index), (entry, order))
                                  for index, order in enumerate(entry['orders'] or [None], 1))
        else:
            record_id = invoice_id(entry) if kind == 'invoice' else entry['id']
            expected[kind][record_id] = (entry, None)

    with ZipFile(workbook) as archive_file:
        doc = ElementTree.fromstring(archive_file.read('xl/workbook.xml'))
        sheets = doc.findall(f'{MAIN_NS}sheets/{MAIN_NS}sheet')
        if (tuple(sheet.attrib['name'] for sheet in sheets) != layout
                or any(sheet.get('state', 'visible') != 'visible' for sheet in sheets)):
            raise ValueError('可见工作表不符合 Excel 设计')
        strings = shared_strings(archive_file)
        for index, name in enumerate(layout):
            sheet = f'xl/worksheets/sheet{index + 1}.xml'
            doc = ElementTree.fromstring(archive_file.read(sheet))
            formulas = {cell.attrib['r']: cell.findtext(f'{MAIN_NS}f') for cell in doc.iter(f'{MAIN_NS}c')
                        if cell.find(f'{MAIN_NS}f') is not None}
            if any('[@[' in (formula or '') or '#REF!' in (formula or '') for formula in formulas.values()):
                raise ValueError(f'{name} 含有 Excel 无法读取的公式引用')
            if any(cell.get('t') == 'e' for cell in doc.iter(f'{MAIN_NS}c')):
                raise ValueError(f'{name} 含有 Excel 公式错误')
            rows = workbook_rows(doc, strings)
            if index == 0:
                if replacement_summary:
                    required_rows = [*range(10, 17), *range(19, 26), *range(28, 48), 50]
                    if (formulas.get('C50') != 'C12+C20' or rows.get('50', {}).get('B') != '全部金额'):
                        raise ValueError('全部金额公式或指标缺失')
                else:
                    required_rows = [10, 11, 12, 15, 16, 17, 18, *range(21, 41 if current else 36)]
                if not {f'C{row}' for row in required_rows} <= formulas.keys():
                    raise ValueError('总览统计公式缺失')
                if current:
                    counts = file_counts(result['files'])
                    for row, (key, label) in enumerate(FILE_METRICS, 43 if replacement_summary else 36):
                        if rows[str(row)].get('B') != label or rows[str(row)].get('C') != str(counts[key]):
                            raise ValueError(f'总览统计与文件结果不符: {label}')
            else:
                kind, headers = details[index - 1]
                verify_detail(archive_file, sheet, doc, rows, headers, kind, conflicts, expected[kind])


def preview(args):
    from workbook import LAYOUT_VERSION, write_workbook

    target = args.run / 'result.json'
    if target.exists():
        return report(read_json(target))
    result = read_json(args.run / 'prepared.json')
    output = Path(result['output'])
    if output.exists() or output.is_symlink():
        raise ValueError('结果目录已存在')
    files = result['files']
    payload = checked_mapping(args.parsed, {row['id'] for row in files if row.get('kind') in PARSE_KINDS})
    for entry in files:
        entry['issues'] = [entry[key] for key in ('issue', 'integrity_issue') if key in entry]
        if entry.get('kind') in PARSE_KINDS:
            parse_record(entry, payload)

    if previous := getattr(args, 'previous_workbook', None):
        previous_invoice_edits(previous, files)

    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix='.发票预览-', dir=output.parent) as temp:
        staging = Path(temp) / OUTPUT
        archive(result, staging)
        result.update(groups=duplicate_groups(files), phase='preview', layout_version=LAYOUT_VERSION)
        write_workbook(staging / WORKBOOK, result)
        verify_workbook(staging / WORKBOOK, staging, result)
        result['workbook_sha256'] = digest(staging / WORKBOOK)
        staging.rename(output)
    save_json(target, result)
    return report(result)


def finish(args):
    from workbook import write_workbook

    target = args.run / 'result.json'
    result = read_json(target)
    output = Path(result['output'])
    if result['phase'] == 'final':
        if result['decision'] != args.decision:
            raise ValueError('本次运行已按用户决定完成')
        return report(result)
    source = Path(result['input']).resolve()
    if output.resolve().is_relative_to(source) or source.is_relative_to(output.resolve()):
        raise ValueError('去重输出目录与原始输入重叠')
    manifest = read_json(args.run / 'manifest.json')
    if (manifest['input'], manifest['output']) != (result['input'], result['output']):
        raise ValueError('去重目录与原始扫描清单不符')
    verify_groups(result)
    workbook = safe_evidence(output, WORKBOOK)
    if digest(workbook) != result['workbook_sha256']:
        raise ValueError('初步工作簿已被修改，停止更新以保留已编辑的数据')

    groups = {group['id']: group for group in result['groups']}
    members = defaultdict(list)
    for entry in result['files']:
        if entry.get('group'):
            members[entry['group']].append(entry)
    removals = []
    available = {}
    for entry in result['files']:
        if entry.get('evidence'):
            try:
                available[entry['id']] = safe_evidence(output, entry['evidence'])
            except (ValueError, OSError) as error:
                entry['evidence_failed'] = True
                entry['issues'].append(f'证据无法验证: {error}')
                entry.pop('evidence')
    if len(set(available.values())) != len(available):
        raise ValueError('不同来源不应共享同一个证据副本')
    for group_id, group in groups.items():
        group['removed_records'] = group['removed_evidence'] = 0
        if args.decision != 'deduplicate' or group['conflict_reasons'] or not group['removable_evidence']:
            continue
        if any(entry['id'] not in available for entry in members[group_id]):
            group['deduplication_issue'] = '证据无法验证，保留组内记录和可用证据'
            continue
        for entry in members[group_id]:
            if entry['representative']:
                continue
            entry['removed'] = True
            removals.append(available[entry['id']])
            group['removed_records'] += row_count(entry)
            group['removed_evidence'] += 1

    result.update(phase='final', decision=args.decision)
    result.setdefault('layout_version', 1)
    with TemporaryDirectory(prefix='.发票更新-', dir=output.parent) as temp:
        staging = Path(temp)
        updated = staging / WORKBOOK
        write_workbook(updated, result)
        verify_workbook(updated, output, result)
        result['workbook_sha256'] = digest(updated)
        updated_state = target.with_suffix('.tmp')
        workbook_backup = staging / 'preview.xlsx'
        shutil.copyfile(workbook, workbook_backup)
        updated_state.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding='utf-8')
        moved = []
        published = False
        try:
            for index, original in enumerate(removals, 1):
                backup = staging / f'evidence-{index}'
                original.rename(backup)
                moved.append((original, backup))
            updated.replace(workbook)
            published = True
            updated_state.replace(target)
        except OSError:
            if published:
                workbook_backup.replace(workbook)
            for original, backup in reversed(moved):
                backup.rename(original)
            raise
    return report(result)


def verify_sources(manifest, result):
    if (manifest['input'], manifest['output']) != (result['input'], result['output']):
        raise ValueError('结果目录或原始输入与扫描清单不符')
    source = Path(manifest['input'])
    files = {entry['id']: entry for entry in result['files']}
    if files.keys() != {entry['id'] for entry in manifest['files']} or len(files) != len(result['files']):
        raise ValueError('本次扫描清单缺少处理结果或存在重复来源编号')
    integrity_errors = []
    for original in manifest['files']:
        record = files[original['id']]
        name = original['path']
        if record['path'] != name or not isinstance(record.get('issues'), list):
            raise ValueError(f"{original['id']} 的来源或处理结果不完整")
        kind = record.get('kind')
        allowed = set(EVIDENCE) if original.get('ext') in IMAGES else {'invoice', 'unclassified'}
        if original['candidate']:
            if result.get('layout_version', 1) >= 2 or kind != 'unclassified':
                if kind not in allowed:
                    raise ValueError(f'{name} 缺少与文件格式相符的处理结果')
            if kind == 'unclassified' and not record['issues']:
                raise ValueError(f'{name} 缺少待分类原因')
        elif kind is not None or not record['issues']:
            raise ValueError(f'{name} 的扫描异常未被保留')
        if record.get('parse_failed') and (
                kind not in PARSE_KINDS or not any(issue.startswith('解析失败:') for issue in record['issues'])):
            raise ValueError(f'{name} 缺少解析失败原因')
        try:
            path = source / name
            info = path.lstat()
            if 'size' in original and (info.st_size, info.st_mtime_ns) != (
                    original['size'], original['mtime_ns']):
                raise ValueError('文件大小或修改时间已改变')
            if fingerprint := original.get('original_sha256'):
                if digest(input_file(source, original)) != fingerprint:
                    raise ValueError('文件内容已改变')
        except (ValueError, OSError) as error:
            integrity_errors.append(f"{original['id']} {name}: {error}")
    if integrity_errors:
        raise ValueError('原始输入校验失败: ' + '；'.join(integrity_errors))


def verify_groups(result):
    files = result['files']
    groups = {group['id']: group for group in result['groups']}
    partitions = duplicate_partitions(files)
    if len(groups) != len(result['groups']) or len(groups) != len(partitions):
        raise ValueError('重复组与来源数据不符')
    grouped = set()
    grouped_sources = set()
    for members in partitions:
        group_id = members[0].get('group')
        group = groups.get(group_id)
        kind = members[0]['kind']
        if (group is None or group_id in grouped or group['kind'] != kind
                or group['sources'] != [entry['path'] for entry in members]
                or group['record_count'] != sum(map(row_count, members))
                or any(entry.get('group') != group_id for entry in members)):
            raise ValueError('重复组成员或记录数与来源不符')
        grouped.add(group_id)
        grouped_sources.update(entry['id'] for entry in members)
        legacy = not any('original_sha256' in entry for entry in members)
        conflicted = bool(group['conflict_reasons'])
        if conflict_reasons(kind, members, legacy=legacy) and not conflicted:
            raise ValueError(f'{group_id} 的重复组冲突保护缺失')
        reps = [entry['id'] for entry in members if entry.get('representative')]
        removed = [entry for entry in members if entry.get('removed')]
        if conflicted:
            if reps or group['representative'] is not None or group['removable_evidence'] or removed:
                raise ValueError(f'{group_id} 的冲突组被错误纳入统计或去重')
        elif len(reps) != 1 or reps[0] != group['representative']:
            raise ValueError(f'{group_id} 缺少唯一的统计代表来源')
        if removed and (result.get('decision') != 'deduplicate'
                        or len(removed) != len(members) - 1
                        or any(entry.get('representative') or not entry.get('evidence') for entry in removed)):
            raise ValueError(f'{group_id} 有未经确认或无证据的去重记录')
        if group.get('removed_evidence', 0) != len(removed) or group.get('removed_records', 0) != sum(
                map(row_count, removed)):
            raise ValueError(f'{group_id} 的实际去重数量不一致')
    for entry in files:
        group_id = entry.get('group')
        if group_id is not None and entry['id'] not in grouped_sources:
            raise ValueError(f"{entry['id']} 不属于任何有效重复组")
        if group_id is None and (entry.get('removed') or entry.get('representative') is False):
            raise ValueError(f"{entry['id']} 的非重复文件被标记为去重或不计入")


def verify(args):
    result = read_json(args.run / 'result.json')
    output = Path(result['output'])
    verify_sources(read_json(args.run / 'manifest.json'), result)
    verify_groups(result)
    verify_workbook(output / WORKBOOK, output, result)
    for entry in result['files']:
        if entry.get('removed') and (output / entry['evidence']).exists():
            raise ValueError(f"{entry['id']} 的多余证据副本仍存在")
    return report(result)


def main():
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')
    parser = argparse.ArgumentParser(description='本地发票整理')
    subcommands = parser.add_subparsers(required=True)
    for action in (scan, prepare, preview, finish, verify):
        command = subcommands.add_parser(action.__name__)
        command.add_argument('--run', type=Path, required=True)
        command.set_defaults(action=action)
        if action is scan:
            command.add_argument('input', type=Path)
            command.add_argument('--output-parent', type=Path)
        elif action is prepare:
            command.add_argument('--classification', type=Path, required=True)
        elif action is preview:
            command.add_argument('--parsed', type=Path, required=True)
            command.add_argument('--previous-workbook', type=Path, help='重跑时继承上一份工作簿的发票替票选择')
        elif action is finish:
            command.add_argument('--decision', choices=('keep', 'deduplicate'), required=True)
    args = parser.parse_args()
    args.run = args.run.resolve()
    try:
        print(json.dumps(args.action(args), ensure_ascii=False, indent=2))
    except (OSError, ValueError, KeyError, TypeError, IndexError, ImportError, BadZipFile, ElementTree.ParseError) as error:
        parser.exit(1, f'发票整理失败: {error}\n')


if __name__ == '__main__':
    main()
