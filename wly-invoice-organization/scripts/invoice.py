import argparse
from collections import Counter, defaultdict
from decimal import Decimal, InvalidOperation
import hashlib
from io import BytesIO
import json
import os
from math import isfinite
from pathlib import Path, PurePosixPath
from posixpath import dirname, join, normpath
import re
import shutil
import sys
from tempfile import TemporaryDirectory
from time import sleep
from urllib.parse import unquote
from xml.etree import ElementTree
from zipfile import BadZipFile, ZipFile

from business import BUSINESS_TYPE, BUSINESS_TYPES, IMAGE_KINDS, UNDECIDED


OUTPUT = '发票整理结果'
WORKBOOK = '发票汇总.xlsx'
REVIEW_WORKBENCH = '审核工作台'
PRELOADED_PAGE = '发票审核.html'
REVIEW_TEMPLATE = Path(__file__).resolve().parents[1] / 'assets' / 'review-workbench'
PARSE_KINDS = IMAGE_KINDS | {'invoice'}
EVIDENCE = {'screenshot': '图片截图', 'invoice': '标准发票', 'unclassified': '待分类',
            'nonstandard': '非标准图片'}
EVIDENCE_DIRECTORY = 'evidence'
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


def excel_lock_file(path):
    return path.name.startswith('~$') and path.suffix.casefold() == '.xlsx'


def scan(args, *, managed=None, exclude=None):
    source = args.input.resolve(strict=True)
    if not source.is_dir():
        raise ValueError('输入必须是目录')
    state = args.run.resolve()
    if managed:
        output = Path(managed['output'])
    else:
        parent = args.output_parent or Path.cwd() / 'output' / state.name
        output = parent.resolve() / OUTPUT
    if (state.is_relative_to(source) or output.is_relative_to(source)
            or state.is_relative_to(output) or output.is_relative_to(state)):
        raise ValueError('输入、运行状态和结果目录须各自独立')
    if not managed and (state.exists() or state.is_symlink() or output.exists() or output.is_symlink()):
        raise ValueError('运行目录或结果目录已存在，请使用新的运行目录或输出父目录')

    def collect(folder):
        try:
            entries = sorted(folder.iterdir(), key=lambda path: (path.name.casefold(), path.name))
        except OSError as error:
            yield {'path': folder.relative_to(source).as_posix(), 'issue': str(error)}
            return
        for path in entries:
            relative = path.relative_to(source).as_posix()
            if managed and managed['mode'] == 'incremental' and relative == managed['processed']:
                continue
            try:
                if is_redirect(path):
                    yield {'path': relative, 'issue': '符号链接或重解析点，未跟随'}
                elif path.is_dir():
                    yield from collect(path)
                elif excel_lock_file(path) and path.is_file():
                    continue
                else:
                    ext = path.suffix.lower()
                    info = path.stat()
                    entry = {'path': relative, 'ext': ext, 'size': info.st_size,
                             'mtime_ns': info.st_mtime_ns}
                    if not path.is_file() or ext not in IMAGES | ({'.pdf', '.ofd'} if managed else {'.pdf'}):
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

    files = [entry for entry in collect(source) if exclude is None or not exclude(entry)]
    for index, entry in enumerate(files, managed.get('next_source', 1) if managed else 1):
        entry.update(id=f'SRC-{index:03}', candidate='issue' not in entry)
    manifest = {'input': str(source), 'output': str(output), 'files': files}
    if managed:
        manifest['managed'] = managed
    else:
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
            allowed.update(IMAGE_KINDS)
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
        if entry['kind'] in IMAGE_KINDS:
            try:
                original = input_file(source, entry)
                entry['sha256'] = entry.get('original_sha256') or digest(original)
            except (ValueError, OSError) as error:
                media = '截图' if entry['kind'] == 'screenshot' else '非标准图片'
                entry['issue'] = f'{media}哈希失败: {error}'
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


def business_type(entry, value, context):
    if value is None or value == '':
        return UNDECIDED
    if value not in BUSINESS_TYPES:
        entry['issues'].append(f'{context}的业务类型不在固定选项中，已标记待判断')
        return UNDECIDED
    return value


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
            'merchant': optional_order_name(order.get('merchant')), 'products': names or None,
            'business_type': business_type(entry, order.get('business_type'), f'记录 {index}'),
            'remark': optional_order_name(order.get('remark')) if entry['kind'] == 'nonstandard' else None}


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
        if entry['kind'] == 'nonstandard':
            entry['business_type'] = business_type(entry, record.get('business_type'), '待拆分记录')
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
    entry.update(number=number, items=items, amount=total,
                 business_type=business_type(entry, record.get('business_type'), '发票'))
    if 'buyer' in record:
        try:
            entry['buyer'] = label(record['buyer'], '购买方名称')
        except ValueError as error:
            entry['buyer'] = None
            entry['issues'].append(str(error))
        if entry['buyer'] is None:
            entry['issues'].append('购买方名称待人工核实')
    if reason:
        entry['issues'].append(reason)
    for key, field in [('number', '发票号码'), ('items', '项目名称'), ('amount', '价税合计')]:
        if entry[key] is None:
            entry['issues'].append(f'{field}待人工核实')


def parse_record(entry, payload):
    image = entry['kind'] in IMAGE_KINDS
    if image:
        entry.update(platform='待识别平台', orders=None)
    else:
        entry.update(number=None, items=None, amount=None, business_type=UNDECIDED)
    try:
        if entry['id'] not in payload:
            raise ValueError('Agent 未返回解析结果')
        record = payload[entry['id']]
        if not isinstance(record, dict):
            raise ValueError('数据类型不正确: 解析结果必须是对象')
        if entry['kind'] == 'nonstandard' and record.get('orders') == []:
            reason = label(record.get('reason'), 'reason') or '图片未识别出有效业务记录'
            entry.update(kind='unclassified', issue=reason)
            entry['issues'].append(reason)
            return
        if image:
            parse_screenshot(entry, record)
        else:
            parse_invoice(entry, record)
    except ValueError as error:
        parse_failure(entry, error)
    if image:
        if entry.get('parse_failed'):
            entry['platform'] = '待识别平台'
        if entry['platform'] == '待识别平台':
            entry['issues'].append('平台待识别')
        if None in (entry['orders'] or [None]):
            media = '截图' if entry['kind'] == 'screenshot' else '非标准图片'
            entry['issues'].append(f'{media}内容待人工拆分')


def archive(manifest, staging):
    directory = manifest['evidence_dir']
    evidence_kinds = manifest.get('evidence_kinds', EVIDENCE)
    folders = {folder for kind, folder in evidence_kinds.items() if kind != 'nonstandard' or
               any(entry.get('kind') == kind for entry in manifest['files'])}
    for folder in folders:
        (staging / directory / folder).mkdir(parents=True, exist_ok=True)
    counters = Counter()
    names = Counter(Path(entry['path']).name.casefold()
                    for entry in manifest['files'] if entry.get('kind') == 'invoice')
    for entry in manifest['files']:
        kind = entry.get('kind')
        if kind not in EVIDENCE:
            continue
        name = Path(entry['path']).name
        folder = Path(directory, evidence_kinds[kind])
        if 'managed' in manifest:
            folder /= entry['id']
        elif kind == 'screenshot':
            platform = re.sub(r'[\x00-\x1f<>:"/\\|?*]', '_', entry['platform'])[:80].rstrip(' .')
            platform = platform or '待识别平台'
            counters[platform.casefold()] += 1
            name = f"{platform}_{counters[platform.casefold()]:03}{Path(name).suffix}"
        elif kind in ('nonstandard', 'unclassified') or names[name.casefold()] > 1:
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


INVOICE_EDIT_FIELDS = {'number': '发票号码', 'items': '项目名称', 'amount': '价税合计（小写）'}


def reviewed_invoice_field(entry, field):
    edits = entry.get('edits', {}).get('1', {}).get('values', {})
    name = INVOICE_EDIT_FIELDS[field]
    if name not in edits:
        value = entry[field]
        return Decimal(value) if field == 'amount' and value is not None else value
    value = edits[name]
    if field == 'items':
        return value.split('\n') if value else None
    if field == 'amount':
        return Decimal(str(value)) if isinstance(value, (int, float)) else None
    return value


def conflict_reasons(kind, members, *, legacy=False):
    if kind == 'invoice':
        fields = {'items': '项目名称不一致', 'amount': '价税合计金额不一致'}
        return [reason for field, reason in fields.items()
                if any(reviewed_invoice_field(member, field) != reviewed_invoice_field(members[0], field)
                       for member in members[1:])]

    platforms = {member['platform'] for member in members} - {'待识别平台'}
    reasons = ['平台识别不一致'] if len(platforms) > 1 else []
    if len({member['kind'] for member in members}) > 1:
        reasons.append('相同图片使用了不同的解析通道')
    media = '截图' if all(member['kind'] == 'screenshot' for member in members) else '图片'
    orders = [member['orders'] for member in members]
    if any(member.get('parse_failed') for member in members):
        return [*reasons, f'组内{media}解析失败，待人工核实']
    counts = {None if rows is None else len(rows) for rows in orders}
    if len(counts) > 1:
        return [*reasons, '订单数量或拆分状态不一致']
    if orders[0] is None and legacy:
        return reasons
    if any(None in (rows or [None]) for rows in orders):
        return [*reasons, f'组内{media}无法确认订单拆分，待人工核实']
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
        if kind in IMAGE_KINDS:
            key = entry.get('sha256')
            kind = 'screenshot'
        elif kind == 'invoice':
            key = reviewed_invoice_field(entry, 'number')
        else:
            continue
        if key:
            partitions[kind, key].append(entry)
    return [members for members in partitions.values() if len(members) > 1]


def duplicate_groups(files, *, previous_groups=()):
    previous = {group['id']: group['conflict_reasons'] for group in previous_groups}
    next_id = max((int(group_id.split('-')[1]) for group_id in previous), default=0)
    used = set()
    groups = []
    if previous:
        former_group = {}
        for entry in files:
            group_id = entry.pop('group', None)
            if group_id not in previous:
                continue
            former_group[entry['id']] = group_id
            reasons = previous[group_id]
            if reasons and entry['issues'][-len(reasons):] == reasons:
                del entry['issues'][-len(reasons):]
    else:
        former_group = {}
    for members in duplicate_partitions(files):
        kind = 'invoice' if members[0]['kind'] == 'invoice' else 'screenshot'
        reasons = conflict_reasons(kind, members)
        group_id = next((former_group[member['id']] for member in members
                         if member['id'] in former_group and former_group[member['id']] not in used), None)
        if group_id is None:
            next_id += 1
            group_id = f'DUP-{next_id:03}'
        used.add(group_id)
        for member in members:
            member['group'] = group_id
            member['issues'].extend(reasons)
        groups.append({
            'id': group_id, 'kind': kind, 'sources': [member['path'] for member in members],
            'record_count': sum(map(row_count, members)), 'conflict_reasons': reasons,
        })
    return groups


def report(result):
    from workbook import file_counts, has_review_columns, is_business_layout, record_id

    files, source_groups = result['files'], result['groups']
    groups = result.get('record_groups', source_groups)
    workbook = Path(result['output']) / result.get('workbook_name', WORKBOOK)
    workbench = workbook.parent / result.get('review_directory', REVIEW_WORKBENCH) / 'index.html'
    preloaded = workbench.with_name(PRELOADED_PAGE)
    review = {}
    business_layout = is_business_layout(result)
    if (result['phase'] == 'final' and has_review_columns(result.get('layout_version', 1), business_layout)
            and workbench.is_file()):
        review = {'review_workbench': (preloaded if preloaded.is_file() else workbench).as_uri()}
        if preloaded.is_file():
            review['review_workbench_import'] = workbench.as_uri()
    return {
        'workbook': str(workbook),
        **review,
        'phase': result['phase'],
        'source_count': len(files),
        **file_counts(files),
        'screenshot_rows': sum(row_count(entry) for entry in files
                               if entry.get('kind') == 'screenshot' and not entry.get('removed')),
        **({'nonstandard_rows': sum(row_count(entry) for entry in files if entry.get('kind') == 'nonstandard')}
           if business_layout else {}),
        'invoice_rows': sum(entry.get('kind') == 'invoice' and not entry.get('removed') for entry in files),
        'duplicate_screenshot_groups': sum(group['kind'] == 'screenshot' for group in groups),
        'duplicate_screenshot_records': sum(group['record_count'] for group in groups if group['kind'] == 'screenshot'),
        'duplicate_invoice_groups': sum(group['kind'] == 'invoice' for group in groups),
        'duplicate_invoice_records': sum(group['record_count'] for group in groups if group['kind'] == 'invoice'),
        'conflict_groups': sum(bool(group['conflict_reasons']) for group in groups),
        'duplicate_groups': groups,
        **({'duplicate_source_groups': source_groups,
            'last_batch': result['last_batch'],
            'unmatched_duplicate_records': [record_id(entry, int(index)) for entry in files
                                            for index, record in entry.get('record_duplicates', {}).items()
                                            if 'group' not in record]}
           if 'record_groups' in result else {}),
        **({'inheritance_warnings': result['inheritance_warnings']} if result.get('inheritance_warnings') else {}),
        'files': [
            {'id': entry['id'], 'source': entry['path'], 'kind': entry.get('kind'),
             'status': file_status(entry), 'issues': list(dict.fromkeys([
                 *entry['issues'], *(record['issue'] for record in entry.get('record_duplicates', {}).values()
                                     if 'issue' in record)])),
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
    if entry['issues'] or any('issue' in record for record in entry.get('record_duplicates', {}).values()):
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
    if rel_path not in archive.namelist():
        return {}
    return {item.attrib['Id']: item.attrib for item in ElementTree.fromstring(archive.read(rel_path))}


def sheet_notes(archive, sheet, relationships, *, with_authors=False):
    notes = {}
    for ref, relationship in relationships.items():
        if relationship['Type'].endswith('/comments'):
            comments = relationship_part(archive, sheet, relationships, ref, 'comments')
            authors = [author.text for author in comments.findall(f'{MAIN_NS}authors/{MAIN_NS}author')]
            for comment in comments.iter(f'{MAIN_NS}comment'):
                text = ''.join(node.text or '' for node in comment.iter(f'{MAIN_NS}t'))
                notes[comment.attrib['ref']] = (
                    {'text': text, 'author': authors[int(comment.attrib['authorId'])]}
                    if with_authors else text
                )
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


def checkbox_controls(archive, sheet, document, relationships):
    from workbook import VML_EXCEL
    from xlsxwriter.utility import xl_rowcol_to_cell

    drawing = document.find(f'{MAIN_NS}legacyDrawing')
    if drawing is None:
        return {}
    vml = relationship_part(archive, sheet, relationships, drawing.attrib[REL_ID], 'vmlDrawing')
    controls = {}
    for client in vml.iter(f'{VML_EXCEL}ClientData'):
        if client.get('ObjectType') != 'Checkbox':
            continue
        col, _, row, _, _, _, _, _ = map(int, client.findtext(f'{VML_EXCEL}Anchor').split(','))
        address = xl_rowcol_to_cell(row, col)
        target = client.findtext(f'{VML_EXCEL}FmlaLink')
        if address in controls or not target or client.find(f'{VML_EXCEL}FmlaMacro') is not None:
            raise ValueError(f'{address} 的表单复选框及 Boolean 链接不完整')
        controls[address] = target.replace('$', '')
    return controls


def detail_sheet_parts(archive):
    from workbook import DETAIL_SHEETS

    root = 'xl/workbook.xml'
    workbook = ElementTree.fromstring(archive.read(root))
    relationships = sheet_relationships(archive, root)
    sheets = {sheet.attrib['name']: sheet.attrib[REL_ID]
              for sheet in workbook.findall(f'{MAIN_NS}sheets/{MAIN_NS}sheet')}
    for kind, name in DETAIL_SHEETS.items():
        if name not in sheets:
            if kind == 'nonstandard':
                continue
            raise ValueError(f'前次工作簿缺少 {name}')
        ref = sheets[name]
        document = relationship_part(archive, root, relationships, ref, 'worksheet')
        target = relationships[ref]['Target']
        path = target.lstrip('/') if target.startswith('/') else normpath(join('xl', target))
        yield kind, path, document


def review_metadata(archive, strings):
    from workbook import REVIEW_FIELDS, REVIEW_META_HEADERS, REVIEW_META_SHEET

    root = 'xl/workbook.xml'
    workbook = ElementTree.fromstring(archive.read(root))
    sheet = workbook.find(f'{MAIN_NS}sheets/{MAIN_NS}sheet[@name="{REVIEW_META_SHEET}"]')
    if sheet is None:
        return {}
    if sheet.get('state') not in ('hidden', 'veryHidden'):
        raise ValueError('人工审核元数据工作表必须隐藏')
    document = relationship_part(archive, root, sheet_relationships(archive, root), sheet.attrib[REL_ID], 'worksheet')
    rows = workbook_rows(document, strings)
    if (rows.pop('1', {}) != {'A': '版本', 'B': '1'}
            or rows.pop('2', {}) != dict(zip('ABC', REVIEW_META_HEADERS))):
        raise ValueError('人工审核字段元数据结构无效')
    result = {}
    for row in rows.values():
        key = row['A'], row['B']
        fields = row['C'].split(',')
        if (key in result or key[0] not in REVIEW_FIELDS or len(set(fields)) != len(fields)
                or not set(fields) <= REVIEW_FIELDS[key[0]].keys()):
            raise ValueError('人工审核字段元数据不匹配或重复')
        result[key] = fields
    return result


def inherit_unclassified(archive, strings, files):
    from workbook import SHEET_NAMES, UNCLASSIFIED

    workbook = 'xl/workbook.xml'
    doc = ElementTree.fromstring(archive.read(workbook))
    sheet = doc.find(f'{MAIN_NS}sheets/{MAIN_NS}sheet[@name="{SHEET_NAMES[3]}"]')
    relationships = sheet_relationships(archive, workbook)
    ref = sheet.attrib[REL_ID]
    doc = relationship_part(archive, workbook, relationships, ref, 'worksheet')
    target = relationships[ref]['Target']
    path = target.lstrip('/') if target.startswith('/') else normpath(join('xl', target))
    notes = sheet_notes(archive, path, sheet_relationships(archive, path), with_authors=True)
    sources = {entry['id']: entry for entry in files if entry.get('kind') == 'unclassified'}
    for index, row in workbook_rows(doc, strings).items():
        if index == '1' or not row.get('A'):
            continue
        entry = sources[row['A']]
        entry['file_edits'] = {
            'values': {field: row.get(col) for col, field in zip('EF', UNCLASSIFIED[4:6])},
            'notes': {field: notes[col + index] for col, field in zip('ABCDEFG', UNCLASSIFIED)
                      if col + index in notes},
        }


def prior_cell(row, cells, col, index, *, boolean=False, money=False):
    value = row.get(col)
    cell = cells.get(f'{col}{index}')
    if boolean:
        if (cell is None or cell.get('t') != 'b' or cell.find(f'{MAIN_NS}f') is not None
                or value not in ('0', '1')):
            raise ValueError(f'前次工作簿 {col}{index} 缺少有效的 Boolean 值')
        return value == '1'
    if money and value is not None and cell.get('t', 'n') == 'n':
        value = float(value)
        if not isfinite(value):
            raise ValueError(f'前次工作簿 {col}{index} 的金额不是有限数值')
    return value


def checkbox_storage_cell(row, cols, field):
    from workbook import CHECKBOX_INDEX, checkbox_value_column

    index = int(row[cols[CHECKBOX_INDEX]])
    if not 1 <= index < 1048576:
        raise ValueError('表单复选框序号超出范围')
    return cols[checkbox_value_column(field)], str(index + 1)


def read_detail_edits(rows, index, cols, cells, notes, kind):
    from workbook import CHECKBOX_INDEX, EDITABLE, INCLUDE, INVOICE_CHECKBOX, REMARK

    row = rows[index]

    values, baselines = {}, {}
    user_notes = {name: notes[col + index] for name, col in cols.items() if col + index in notes}
    for field, baseline in EDITABLE[kind].items():
        if field not in cols or (field == REMARK and INCLUDE not in cols):
            continue
        boolean = field in (INCLUDE, INVOICE_CHECKBOX)
        money = field in ('实际支付金额', '价税合计（小写）')
        if boolean and CHECKBOX_INDEX in cols:
            col, storage_row = checkbox_storage_cell(row, cols, field)
            value = prior_cell(rows.get(storage_row, {}), cells, col, storage_row, boolean=True)
        else:
            value = prior_cell(row, cells, cols[field], index, boolean=boolean, money=money)
        if baseline in cols:
            original = prior_cell(row, cells, cols[baseline], index, boolean=boolean, money=money)
        elif field in ('替票状态', REMARK, BUSINESS_TYPE):
            original = None
        else:
            continue  # Older layouts do not have a baseline for every editable text field.
        if field == BUSINESS_TYPE:
            if value not in BUSINESS_TYPES:
                continue
            if original not in BUSINESS_TYPES:
                original = UNDECIDED if value != UNDECIDED else None
        # A saved Boolean choice remains authoritative even when it matches its old baseline.
        if boolean or value != original:
            values[field] = value
            baselines[field] = original
    return {'values': values, 'baselines': baselines, 'notes': user_notes}


def previous_workbook_edits(path, files, *, strict=False):
    from workbook import (
        DETAIL_SHEETS, GROUP_HISTORY, GROUP_NONE, INCLUDE, INVOICE_SOURCE, RECORD_GROUP, REPEAT, REVIEW,
        REVIEW_FIELDS, REVIEW_STATES, ROW_KEY,
        detail_records, record_id,
    )

    warnings = []
    with ZipFile(path) as archive:
        strings = shared_strings(archive)
        metadata = review_metadata(archive, strings) if strict else {}
        selections = workbook_group_selections(archive, strings)
        selection_members = defaultdict(set)
        for kind, sheet_path, doc in detail_sheet_parts(archive):
            entries = [entry for entry in files if entry.get('kind') == kind]
            records = {(record_id(entry, position), key) if strict else key: (entry, position)
                       for entry in entries for position, _, key in detail_records(entry) if key or strict}
            rows = workbook_rows(doc, strings)
            cols = {name: col for col, name in rows.pop('1', {}).items() if name}
            if '记录编号' not in cols:
                raise ValueError(f'前次工作簿 {kind} 缺少记录编号')
            key_col = cols.get(ROW_KEY) or (cols.get(INVOICE_SOURCE) if kind == 'invoice' else None)
            if strict and (key_col is None or REVIEW not in cols):
                raise ValueError(f'前次工作簿 {kind} 缺少行匹配键或人工审核情况')
            rels = sheet_relationships(archive, sheet_path)
            notes = sheet_notes(archive, sheet_path, rels, with_authors=True)
            cells = {cell.attrib['r']: cell for cell in doc.iter(f'{MAIN_NS}c')}
            matches = {}
            if not key_col:
                matches = previous_evidence_rows(path, doc, rows, cols, rels, kind, entries)
            seen = set()
            unmatched = 0
            for index, row in rows.items():
                identifier = row.get(cols['记录编号'])
                if not identifier:
                    continue
                if group := row.get(cols.get(RECORD_GROUP)):
                    selection_members[group].add(identifier)
                key = (identifier, row.get(key_col)) if strict else row.get(key_col)
                match = records.get(key) if key_col else matches.get(index)
                if match is None:
                    if strict:
                        raise ValueError(f'完成表记录 {identifier} 与历史快照的身份不符')
                    edit = read_detail_edits(rows, index, cols, cells, notes, kind)
                    if (any(value != edit['baselines'][field] for field, value in edit['values'].items())
                            or any(comment['author'] != '发票整理' for comment in edit['notes'].values())):
                        unmatched += 1
                    continue
                entry, position = match
                identity = entry['id'], position
                if identity in seen:
                    raise ValueError('前次工作簿存在重复的明细行身份')
                seen.add(identity)
                edit = read_detail_edits(rows, index, cols, cells, notes, kind)
                if group := row.get(cols.get(RECORD_GROUP)):
                    if group not in selections:
                        raise ValueError(f'{identifier} 缺少重复记录组的计入选择')
                    if selections[group] != GROUP_HISTORY:
                        edit['values'][INCLUDE] = selections[group] == identifier
                if old_note := edit['notes'].pop('重复处理结果', None):
                    edit['notes'].setdefault(REPEAT, old_note)
                if strict:
                    status = row.get(cols[REVIEW])
                    if status not in REVIEW_STATES:
                        raise ValueError(f'{identifier} 的历史审核状态无效')
                    unknown = metadata.pop((kind, identifier), None)
                    blank = [field for field, name in REVIEW_FIELDS[kind].items()
                             if name in cols and row.get(cols[name]) is None]
                    if unknown is None:
                        unknown = blank if status in REVIEW_STATES[3:5] else []
                    if not set(unknown) <= set(blank):
                        raise ValueError(f'{identifier} 的无法确定字段与审核记录不符')
                    edit.update(review=status, unknown=unknown, preserve_notes=True)
                entry.setdefault('edits', {})[str(position)] = edit
            if strict and len(seen) != len(records):
                raise ValueError(f'完成表 {kind} 存在缺失的历史记录')
            if unmatched:
                name = DETAIL_SHEETS[kind]
                warnings.append(f'上一份工作簿的{name}中有 {unmatched} 条人工修改记录无法匹配本次来源。')
        if metadata:
            raise ValueError('完成表包含无法匹配的审核记录元数据')
        if selections.keys() != selection_members.keys() or any(
                choice not in (GROUP_NONE, GROUP_HISTORY, None) and choice not in selection_members[group]
                for group, choice in selections.items()):
            raise ValueError('完成表的重复记录组包含无效的计入选择')
        if strict:
            inherit_unclassified(archive, strings, files)
    return warnings


def workbook_group_selections(archive, strings):
    from workbook import GROUP_HEADER_ROW, SHEET_NAMES

    part = 'xl/workbook.xml'
    workbook = ElementTree.fromstring(archive.read(part))
    summary = workbook.find(f'{MAIN_NS}sheets/{MAIN_NS}sheet[@name="{SHEET_NAMES[0]}"]')
    if summary is None:
        return {}
    page = relationship_part(archive, part, sheet_relationships(archive, part), summary.attrib[REL_ID], 'worksheet')
    rows = workbook_rows(page, strings)
    if rows.get(str(GROUP_HEADER_ROW), {}).get('A') != '重复记录组':
        return {}
    choices = {}
    for index, row in rows.items():
        if int(index) <= GROUP_HEADER_ROW or not (group := row.get('A')):
            continue
        if not re.fullmatch(r'DUP-\d{3,}', group) or group in choices:
            raise ValueError('完成表的重复记录组编号无效或重复')
        choices[group] = row.get('B')
    return choices


def previous_evidence_rows(path, doc, rows, cols, rels, kind, entries):
    """Migrate older layouts when their evidence identifies a single source."""
    fingerprints = defaultdict(list)
    for entry in entries:
        if fingerprint := entry.get('original_sha256'):
            name = PurePosixPath(entry['path']).name if kind == 'invoice' else None
            fingerprints[fingerprint, name].append(entry)
    links = {}
    previous_sources = defaultdict(set)
    previous_counts = Counter()
    cache = {}
    for link in doc.findall(f'{MAIN_NS}hyperlinks/{MAIN_NS}hyperlink'):
        address = link.attrib['ref']
        index = address[len(cols['源文件']):]
        record = rows.get(index, {}).get(cols['记录编号'])
        if not record or not index.isdigit() or not address.startswith(cols['源文件']):
            continue
        relative = unquote(rels.get(link.get(REL_ID), {}).get('Target', '')).replace(chr(92), '/')
        if relative not in cache:
            try:
                evidence = safe_evidence(path.parent, relative)
                cache[relative] = digest(evidence), evidence.name if kind == 'invoice' else None
            except (ValueError, OSError):
                cache[relative] = None
        if key := cache[relative]:
            links[index] = key, record
            previous_sources[key].add(record.rsplit('-', 1)[0] if kind == 'screenshot' else record)
            previous_counts[key] += 1
    matches = {}
    for index, (key, record) in links.items():
        if len(fingerprints[key]) != 1 or len(previous_sources[key]) != 1:
            continue
        entry = fingerprints[key][0]
        position = 1
        if kind == 'screenshot':
            suffix = record.rsplit('-', 1)[-1]
            if not suffix.isdigit():
                continue
            position = max(1, int(suffix))
            orders = entry['orders'] or [None]
            old_split = rows[index].get(cols['订单拆分状态'])
            if (previous_counts[key] != len(orders) or position > len(orders)
                    or old_split != ('正常' if orders[position - 1] else '待人工拆分')):
                continue
        matches[index] = entry, position
    return matches


def verify_detail(archive, sheet, doc, rows, headers, kind, groups, expected, layout_version, *, check_values=False):
    from workbook import (
        BATCH_NUMBER, BUYER, DUPLICATE_ISSUE, EDITABLE, GROUP_CHECK_OFF, GROUP_CHECK_ON, INCLUDE, INCLUSION_VALUE,
        INVOICE_BASELINE, INVOICE_CHECKBOX, INVOICE_SOURCE, RECORD_GROUP, REPEAT,
        REVIEW, ROW_KEY, SCREEN_ORDER_NAMES, STATES, checkbox_fields, checkbox_value_column,
        detail_data, detail_formulas, review_states, screenshot_order_names, source_key,
    )
    from xlsxwriter.utility import xl_cell_to_rowcol, xl_col_to_name

    header = rows.pop('1', {})
    columns = {name: xl_col_to_name(index) for index, name in enumerate(headers)}
    manual = INCLUDE in columns
    if [header.get(column) for column in columns.values()] != list(headers):
        raise ValueError(f'{kind} 的工作表字段不符合 Excel 设计')
    table_ref = doc.find(f'{MAIN_NS}tableParts/{MAIN_NS}tablePart')
    if table_ref is None:
        raise ValueError(f'{kind} 缺少 Excel 表格')
    relationships = sheet_relationships(archive, sheet)
    table = relationship_part(archive, sheet, relationships, table_ref.attrib[REL_ID], 'table')
    table_filter = table.find(f'{MAIN_NS}autoFilter')
    if table_filter is None:
        raise ValueError(f'{kind} 缺少 Excel 表格筛选')
    pane = doc.find(f'{MAIN_NS}sheetViews/{MAIN_NS}sheetView/{MAIN_NS}pane')
    if pane is None or pane.get('state') != 'frozen' or pane.get('ySplit') != '1':
        raise ValueError(f'{kind} 上未冻结首行')
    if manual:
        visible = headers.index('源文件') + 1 + sum(field in columns for field in (REVIEW, BATCH_NUMBER, DUPLICATE_ISSUE, BUYER))
        hidden = {index for col in doc.findall(f'{MAIN_NS}cols/{MAIN_NS}col') if col.get('hidden') == '1'
                  for index in range(int(col.attrib['min']), int(col.attrib['max']) + 1)}
        if (pane.get('xSplit') != '1' or hidden.intersection(range(1, visible + 1))
                or not set(range(visible + 1, len(headers) + 1)) <= hidden):
            raise ValueError(f'{kind} 的冻结列或隐藏辅助列缺失')
        sheet_columns = {name: col for col, name in header.items() if name}
        table_end = xl_cell_to_rowcol(table.attrib['ref'].split(':')[-1])[1] + 1
        for field in checkbox_fields(kind):
            storage = sheet_columns.get(checkbox_value_column(field))
            if not storage:
                raise ValueError(f'{kind} 缺少 {field} 的 Boolean 储存列')
            storage_index = xl_cell_to_rowcol(storage + '1')[1] + 1
            if storage_index <= table_end or storage_index not in hidden:
                raise ValueError(f'{kind} 的 Boolean 储存列须隐藏在表格之外')
    if kind in PARSE_KINDS and not doc.findall(f'{MAIN_NS}conditionalFormatting/{MAIN_NS}cfRule'):
        raise ValueError(f'{kind} 缺少条件格式规则')
    validations = doc.findall(f'{MAIN_NS}dataValidations/{MAIN_NS}dataValidation')
    allowed_review_states = review_states(layout_version)
    for field, options in ((REVIEW, allowed_review_states), (BUSINESS_TYPE, BUSINESS_TYPES)):
        if field not in columns:
            continue
        col = columns[field]
        last_row = max(2, len(expected) + 1)
        filter_end = xl_cell_to_rowcol(table_filter.attrib['ref'].split(':')[-1])
        table_columns = [item.get('name') for item in table.findall(f'{MAIN_NS}tableColumns/{MAIN_NS}tableColumn')]
        if (table_columns != list(headers) or table_filter.get('ref') != table.get('ref')
                or filter_end != (last_row - 1, len(headers) - 1)
                or not any(item.get('type') == 'list'
                           and (item.get('sqref') or '').split(':')[0] == col + '2'
                           and item.get('sqref', '').split(':')[-1].rstrip('0123456789') == col
                           and xl_cell_to_rowcol(item.attrib['sqref'].split(':')[-1])[0] >= last_row - 1
                           and item.get('showDropDown') != '1'
                           and item.findtext(f'{MAIN_NS}formula1') == '"' + ','.join(options) + '"'
                           for item in validations)):
            raise ValueError(f'{kind} 的{field}未纳入表格或下拉选项不正确')
    if kind in IMAGE_KINDS:
        substitution_cell = columns['替票状态'] + '2'
        if not any(item.get('type') == 'list'
                   and (item.get('sqref') or '').split(':', 1)[0] == substitution_cell
                   and (item.findtext(f'{MAIN_NS}formula1') or '').strip('"').split(',') == list(STATES)
                   for item in validations):
            raise ValueError('替票状态下拉框缺失或选项不正确')

    comments = sheet_notes(archive, sheet, relationships, with_authors=True)
    notes = {address: comment['text'] for address, comment in comments.items()}
    if manual or INVOICE_CHECKBOX in columns:
        cells = {cell.attrib['r']: cell for cell in doc.iter(f'{MAIN_NS}c')}
    if manual:
        controls = checkbox_controls(archive, sheet, doc, relationships)
        expected_controls = {}
    elif INVOICE_CHECKBOX in columns:
        styles = checkbox_styles(archive)
    links = {}
    for link in doc.findall(f'{MAIN_NS}hyperlinks/{MAIN_NS}hyperlink'):
        relationship = relationships.get(link.get(REL_ID), {})
        if (link.get('location') or relationship.get('TargetMode') != 'External'
                or not relationship.get('Type', '').endswith('/hyperlink')):
            raise ValueError(f'{kind} 的证据链接必须指向外部文件路径')
        address = link.attrib['ref']
        if address in links:
            raise ValueError(f'单元格 {address} 有重复证据链接')
        links[address] = unquote(relationship['Target']).replace('\\', '/')

    record_col = columns['来源文件编号' if kind == 'unclassified' else '记录编号']
    data_rows = {row[record_col]: (index, row) for index, row in rows.items() if row.get(record_col)}
    if (data_rows.keys() != expected.keys()
            or len(data_rows) != sum(bool(row.get(record_col)) for row in rows.values())):
        raise ValueError(f'{kind} 的工作表记录与来源清单不符')
    expected_links = {}
    formulas = detail_formulas(kind) if manual else {}
    link_col = columns['源文件']
    for record_id, (entry, order, position, key) in expected.items():
        index, row = data_rows[record_id]
        if REVIEW in columns and row.get(columns[REVIEW]) not in allowed_review_states:
            raise ValueError(f'{record_id} 的人工审核情况缺失或无效')
        conflict = bool(groups.get(entry.get('group'), {}).get('conflict_reasons'))
        address = link_col + index
        if entry.get('evidence'):
            expected_links[address] = entry['evidence']
        elif row.get(link_col) != '证据不可用':
            raise ValueError(f'{record_id} 缺少证据异常状态')
        if kind == 'unclassified':
            edit = entry.get('file_edits', {})
            values = edit.get('values', {})
            if (row.get('E') != values.get('分类状态', '待人工分类')
                    or row.get('F') != values.get('异常原因', '\n'.join(entry['issues'])[:32767])
                    or row.get('B') != Path(entry['path']).name
                    or row.get('C') != (entry['ext'][1:].upper() if entry['ext'] in ('.pdf', '.ofd') else '图片')
                    or row.get('D') != (str(entry['size']) if entry.get('size') is not None else None)):
                raise ValueError(f'{record_id} 的待分类记录不完整')
            if check_values:
                verify_preserved_notes(comments, columns, index, edit.get('notes', {}))
            continue
        if manual:
            data = detail_data(entry, position, order, key, groups)
            for field in (REPEAT, ROW_KEY, BATCH_NUMBER, RECORD_GROUP, DUPLICATE_ISSUE,
                          *(('来源文件编号', '订单拆分状态') if kind in IMAGE_KINDS else ())):
                if field not in columns:
                    continue
                if row.get(columns[field]) != data[field]:
                    raise ValueError(f'{record_id} 的 {field} 与来源不符')
            if BUSINESS_TYPE in columns:
                type_baseline = EDITABLE[kind][BUSINESS_TYPE]
                if (row.get(columns[BUSINESS_TYPE]) not in BUSINESS_TYPES
                        or row.get(columns[type_baseline]) != data[type_baseline]):
                    raise ValueError(f'{record_id} 的业务类型或初始值不符')
            for field in checkbox_fields(kind):
                address = columns[field] + index
                checkbox = cells.get(address)
                grouped = field == INCLUDE and data.get(RECORD_GROUP)
                read_only = grouped and INCLUSION_VALUE in columns
                cell_type = 'str' if read_only else 'b'
                values = (GROUP_CHECK_OFF, GROUP_CHECK_ON) if read_only else ('0', '1')
                if (checkbox is None or checkbox.get('t') != cell_type
                        or checkbox.find(f'{MAIN_NS}f') is None or checkbox.findtext(f'{MAIN_NS}v') not in values):
                    raise ValueError(f'{record_id} 缺少有效的 {field} 勾选状态')
                col, storage_row = checkbox_storage_cell(row, sheet_columns, field)
                if not grouped:
                    expected_controls[address] = col + storage_row
                stored = prior_cell(rows.get(storage_row, {}), cells, col, storage_row, boolean=True)
                if check_values and (stored != data[field] or (row.get(columns[field]) == values[1]) != data[field]):
                    raise ValueError(f'{record_id} 的 {field} 与结构化数据不符')
                baseline = EDITABLE[kind][field]
                if prior_cell(row, cells, columns[baseline], index, boolean=True) != data[baseline]:
                    raise ValueError(f'{record_id} 的 {field} 初始值不符')
            if INCLUSION_VALUE in columns:
                effective = cells.get(columns[INCLUSION_VALUE] + index)
                if (effective is None or effective.get('t') != 'b' or effective.find(f'{MAIN_NS}f') is None
                        or effective.findtext(f'{MAIN_NS}v') != str(int(data[INCLUDE]))):
                    raise ValueError(f'{record_id} 的计入统计值与结构化数据不符')
            for field in formulas:
                cell = cells.get(columns[field] + index)
                if cell is None or cell.find(f'{MAIN_NS}f') is None:
                    raise ValueError(f'{record_id} 缺少 {field} 公式')
            if check_values:
                for field, value in data.items():
                    if field not in columns or field in checkbox_fields(kind):
                        continue
                    actual = prior_cell(row, cells, columns[field], index, boolean=isinstance(value, bool),
                                        money=field in ('实际支付金额', '价税合计（小写）', '初始金额', '初始合计'))
                    expected_value = (value[:32767] or None) if isinstance(value, str) else value
                    if actual != expected_value:
                        raise ValueError(f'{record_id} 的 {field} 与结构化数据不符')
                edit = entry.get('edits', {}).get(str(position), {})
                if edit.get('preserve_notes'):
                    verify_preserved_notes(comments, columns, index, edit['notes'])
        conflict = conflict and RECORD_GROUP not in columns
        note_col = columns[REPEAT if manual else '重复处理结果'] if conflict else link_col
        text = notes.get(note_col + index, '')
        saved_note = entry.get('edits', {}).get(str(position), {}).get('preserve_notes') and (
            entry.get('edits', {}).get(str(position), {}).get('notes', {}).get(REPEAT if conflict else '源文件'))
        if (entry['issues'] and not text) or (entry.get('parse_failed') and '解析失败:' not in text and not saved_note):
            raise ValueError(f'{record_id} 缺少异常 Notes')
        if manual:
            continue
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
            default = '替票' in PurePosixPath(entry['path']).name
            if (checkbox is None or checkbox.get('t') != 'b' or checkbox.get('s') not in styles
                    or checkbox.find(f'{MAIN_NS}f') is not None
                    or row.get(columns[INVOICE_CHECKBOX]) not in ('0', '1')
                    or baseline is None or baseline.get('t') != 'b'
                    or row.get(columns[INVOICE_BASELINE]) != str(int(default))
                    or row.get(columns[INVOICE_SOURCE]) != source_key(entry)):
                raise ValueError(f'{record_id} 的原生替票复选框或来源基准缺失')
            if (inclusion is None or inclusion.find(f'{MAIN_NS}f') is None
                    or row.get(columns['统计计入']) not in ('是', '否', '待核实')):
                raise ValueError(f'{record_id} 缺少自动计算的统计计入状态')
    if manual and (controls != expected_controls or len(set(controls.values())) != len(controls)):
        raise ValueError(f'{kind} 缺少表单复选框或关联的 Boolean 单元格不符')
    if links != expected_links:
        raise ValueError(f'{kind} 的工作簿链接与对应证据副本不匹配')


def verify_preserved_notes(comments, columns, index, saved):
    for field, note in saved.items():
        if field in columns and note['text']:
            expected = {'text': note['text'][:32767], 'author': note['author'] or '发票整理'}
            if comments.get(columns[field] + index) != expected:
                raise ValueError(f'历史 Notes 未正确继承：{field} {index}')


def verify_workbook(workbook, evidence_root, result, *, check_values=False):
    from workbook import (
        FILE_METRICS, INVOICE_SUMMARY_LAYOUT, MANUAL_LAYOUT, SHEET_NAMES,
        REVIEW_META_SHEET, SUMMARY_FILE_ROW, SUMMARY_TOTAL_ROW, UNCLASSIFIED, detail_records, file_counts, invoice_headers,
        canonical_data, group_choices, is_business_layout, record_id, screenshot_headers,
        verify_dashboard,
    )

    layout_version = result.get('layout_version', 1)
    current = layout_version >= 2
    modern = is_business_layout(result)
    layout = SHEET_NAMES if modern else SHEET_NAMES[:4] if current else SHEET_NAMES[:3]
    replacement_summary = layout_version >= INVOICE_SUMMARY_LAYOUT
    details = [('screenshot', screenshot_headers(layout_version, modern)),
               ('invoice', invoice_headers(layout_version, modern))]
    if current:
        details.append(('unclassified', UNCLASSIFIED))
    if modern:
        details.append(('nonstandard', screenshot_headers(layout_version, modern)))
    expected = {kind: {} for kind, _ in details}
    manual = layout_version >= MANUAL_LAYOUT
    groups = {group['id']: group for group in result['groups']}
    copies = set()
    for entry in result['files']:
        kind = entry.get('kind')
        if kind not in expected or entry.get('removed'):
            continue
        if evidence := entry.get('evidence'):
            if entry.get('copy_failed') or entry.get('evidence_failed'):
                raise ValueError(f"{entry['id']} 的证据异常状态与链接矛盾")
            copy = safe_evidence(evidence_root, evidence)
            if manual:
                if copy in copies:
                    raise ValueError('不同来源不应共享同一个证据副本')
                copies.add(copy)
                if entry.get('original_sha256') and digest(copy) != entry['original_sha256']:
                    raise ValueError(f"{entry['id']} 的证据文件内容与原始扫描清单不符")
            if (kind in ('nonstandard', 'unclassified') or result.get('managed')) and evidence != Path(
                    result.get('evidence_dir', '证据文件'), result.get('evidence_kinds', EVIDENCE)[kind],
                    entry['id'], Path(entry['path']).name).as_posix():
                raise ValueError(f"{entry['id']} 的证据归档路径有误")
        elif not (entry.get('copy_failed') or entry.get('evidence_failed')
                  or any(issue.startswith(('证据复制失败:', '证据无法验证:')) for issue in entry['issues'])):
            raise ValueError(f"{entry['id']} 缺少证据副本或异常说明")
        if kind == 'unclassified':
            expected[kind][entry['id']] = entry, None, None, None
        else:
            for index, order, key in detail_records(entry):
                identifier = record_id(entry, index)
                expected[kind][identifier] = entry, order, index, key

    with ZipFile(workbook) as archive_file:
        doc = ElementTree.fromstring(archive_file.read('xl/workbook.xml'))
        sheets = doc.findall(f'{MAIN_NS}sheets/{MAIN_NS}sheet')
        core_sheets = sheets[:-1] if sheets and sheets[-1].get('name') == REVIEW_META_SHEET else sheets
        if (tuple(sheet.attrib['name'] for sheet in core_sheets) != layout
                or any(sheet.get('state', 'visible') != 'visible' for sheet in core_sheets)):
            raise ValueError('可见工作表不符合 Excel 设计')
        strings = shared_strings(archive_file)
        expected_choices = {identifier: selected for identifier, _, selected in group_choices(canonical_data(result))}
        if workbook_group_selections(archive_file, strings) != expected_choices:
            raise ValueError('完成表的重复记录计入选择与结构化数据不符')
        expected_meta = {(kind, record): flags for kind, records in expected.items() for record, (entry, _, pos, _) in records.items()
                         if (flags := entry.get('edits', {}).get(str(pos), {}).get('unknown'))}
        if review_metadata(archive_file, strings) != expected_meta:
            raise ValueError('人工审核字段元数据与结构化数据不符')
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
                if modern or (manual and rows.get('2', {}).get('A') == '发票整理总览'):
                    verify_dashboard(formulas, rows, result['files'], modern)
                    continue
                if manual:
                    required_rows = [*range(10, 17), *range(19, 26), *range(28, 32), *range(34, 49),
                                     *range(SUMMARY_FILE_ROW, SUMMARY_FILE_ROW + len(FILE_METRICS)), SUMMARY_TOTAL_ROW]
                    if (formulas.get(f'C{SUMMARY_TOTAL_ROW}') != 'C12+C20'
                            or rows.get(str(SUMMARY_TOTAL_ROW), {}).get('B') != '全部金额'):
                        raise ValueError('全部金额公式或指标缺失')
                elif replacement_summary:
                    required_rows = [*range(10, 17), *range(19, 26), *range(28, 48), 50]
                    if (formulas.get('C50') != 'C12+C20' or rows.get('50', {}).get('B') != '全部金额'):
                        raise ValueError('全部金额公式或指标缺失')
                else:
                    required_rows = [10, 11, 12, 15, 16, 17, 18, *range(21, 41 if current else 36)]
                if not {f'C{row}' for row in required_rows} <= formulas.keys():
                    raise ValueError('总览统计公式缺失')
                if current:
                    counts = file_counts(result['files'])
                    start = SUMMARY_FILE_ROW if manual else 43 if replacement_summary else 36
                    for row, (key, label) in enumerate(FILE_METRICS, start):
                        if rows[str(row)].get('B') != label or rows[str(row)].get('C') != str(counts[key]):
                            raise ValueError(f'总览统计与文件结果不符: {label}')
            else:
                kind, headers = details[index - 1]
                verify_detail(archive_file, sheet, doc, rows, headers, kind, groups, expected[kind], layout_version,
                              check_values=check_values)


def publish_directory(staged, target):
    for delay in (0.05, 0.15, 0.45, 0.75):
        try:
            staged.rename(target)
            return
        except PermissionError as error:
            # Windows can briefly deny a rename while newly copied files are still open.
            if getattr(error, 'winerror', None) not in (5, 32, 33) or target.exists() or target.is_symlink():
                raise
            sleep(delay)
    staged.rename(target)


def bundle_review_workbench(output, canonical=None, workbook=None, *, directory=REVIEW_WORKBENCH,
                            workbook_name=WORKBOOK, previous=None, evidence_root=None):
    target = output / directory
    if target.exists() or target.is_symlink():
        return
    if canonical is not None:
        from review_workbench import render_preloaded_workbench

        # The whole output directory is staged and published together by preview().
        shutil.copytree(REVIEW_TEMPLATE, target)
        render_preloaded_workbench(target / 'index.html', target / PRELOADED_PAGE,
                                   canonical, workbook, output, workbook_name, previous=previous,
                                   evidence_root=evidence_root)
        return
    with TemporaryDirectory(prefix='.审核工作台-', dir=output) as temp:
        staged = Path(temp) / REVIEW_WORKBENCH
        shutil.copytree(REVIEW_TEMPLATE, staged)
        publish_directory(staged, target)


def parse_batch(args, result, next_nonstandard_record=1):
    files = result['files']
    payload = checked_mapping(args.parsed, {row['id'] for row in files if row.get('kind') in PARSE_KINDS})
    for entry in files:
        entry['issues'] = [entry[key] for key in ('issue', 'integrity_issue') if key in entry]
        if entry.get('kind') in PARSE_KINDS:
            parse_record(entry, payload)
        if entry.get('kind') == 'nonstandard':
            entry['first_record'] = next_nonstandard_record
            next_nonstandard_record += row_count(entry)
    return next_nonstandard_record


def preview(args):
    from workbook import BUSINESS_REVIEW_LAYOUT, REVIEW_V1_2_LAYOUT, canonical_data, has_review_columns, render_workbook

    target = args.run / 'result.json'
    if target.exists():
        return report(read_json(target))
    result = read_json(args.run / 'prepared.json')
    output = Path(result['output'])
    if output.exists() or output.is_symlink():
        raise ValueError('结果目录已存在')
    next_nonstandard_record = parse_batch(args, result)
    files = result['files']
    review_compatible = getattr(args, 'review_compatible', False)
    if review_compatible and next_nonstandard_record > 1:
        raise ValueError('四表审核兼容模式无法容纳非标准图片记录。请使用默认五表模式生成工作簿及审核工作台。')

    if previous := getattr(args, 'previous_workbook', None):
        result['inheritance_warnings'] = previous_workbook_edits(previous.resolve(), files)

    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix='.发票预览-', dir=output.parent) as temp:
        staging = Path(temp) / OUTPUT
        result['evidence_dir'] = EVIDENCE_DIRECTORY
        archive(result, staging)
        layout_version = REVIEW_V1_2_LAYOUT if review_compatible else BUSINESS_REVIEW_LAYOUT
        result.update(groups=duplicate_groups(files), phase='preview', layout_version=layout_version)
        canonical = canonical_data(result)
        workbook = render_workbook(canonical, staging)
        verify_workbook(BytesIO(workbook), staging, result)
        (staging / WORKBOOK).write_bytes(workbook)
        if has_review_columns(layout_version, not review_compatible):
            bundle_review_workbench(staging, canonical, workbook)
        publish_directory(staging, output)
    save_json(target, result)
    return report(result)


def finish(args):
    from workbook import has_review_columns, is_business_layout

    target = args.run / 'result.json'
    result = read_json(target)
    verify_result(args.run, result)
    if has_review_columns(result.get('layout_version', 1), is_business_layout(result)):
        bundle_review_workbench(Path(result['output']))
    if result['phase'] != 'final':
        result['phase'] = 'final'
        save_json(target, result)
    return report(result)


def verify_sources(manifest, result):
    from workbook import is_business_layout

    if (manifest['input'], manifest['output']) != (result['input'], result['output']):
        raise ValueError('结果目录或原始输入与扫描清单不符')
    source = Path(manifest['input'])
    files = {entry['id']: entry for entry in result['files']}
    if files.keys() != {entry['id'] for entry in manifest['files']} or len(files) != len(result['files']):
        raise ValueError('本次扫描清单缺少处理结果或存在重复来源编号')
    integrity_errors = []
    business_layout = is_business_layout(result)
    next_nonstandard_record = result.get('managed', {}).get('next_nonstandard', 1)
    for original in manifest['files']:
        record = files[original['id']]
        name = original['path']
        if (record['path'] != name or record.get('original_sha256') != original.get('original_sha256')
                or not isinstance(record.get('issues'), list)):
            raise ValueError(f"{original['id']} 的来源或处理结果不完整")
        kind = record.get('kind')
        if kind == 'nonstandard':
            if (not business_layout
                    or record.get('first_record') != next_nonstandard_record):
                raise ValueError(f'{name} 的非标准图片记录编号不连续或布局不匹配')
            next_nonstandard_record += row_count(record)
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
    from workbook import MANUAL_LAYOUT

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
        kind = 'invoice' if members[0]['kind'] == 'invoice' else 'screenshot'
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
        if result.get('layout_version', 1) >= MANUAL_LAYOUT:
            if group['conflict_reasons'] != conflict_reasons(kind, members):
                raise ValueError(f'{group_id} 的冲突原因与解析结果不符')
        elif any(entry.get('removed') for entry in members) and conflicted:
            raise ValueError(f'{group_id} 的旧版冲突组缺少记录')
    for entry in files:
        if entry.get('group') is not None and entry['id'] not in grouped_sources:
            raise ValueError(f"{entry['id']} 不属于任何有效重复组")
        if result.get('layout_version', 1) >= MANUAL_LAYOUT and entry.get('removed'):
            raise ValueError(f"{entry['id']} 的明细和证据必须保留")


def verify_result(run, result):
    output = Path(result['output'])
    verify_sources(read_json(run / 'manifest.json'), result)
    verify_groups(result)
    verify_workbook(safe_evidence(output, WORKBOOK), output, result)


def verify(args):
    result = read_json(args.run / 'result.json')
    verify_result(args.run, result)
    return report(result)


def begin(args):
    from workspace import begin_run

    return begin_run(args)


def commit(args):
    from workspace import commit_run

    return commit_run(args)


def read_ofd(path, image_dir=None):
    """Read the text layer and optionally extract referenced page bitmaps."""
    def resolve(owner, relative):
        from posixpath import dirname, join, normpath

        name = normpath(relative.lstrip('/') if relative.startswith('/') else join(dirname(owner), relative))
        if name.startswith('../') or name == '..' or '\\' in name:
            raise ValueError('OFD 文档内的路径无效')
        return name

    def read(archive, name):
        if archive.getinfo(name).file_size > 32 * 1024 ** 2:
            raise ValueError(f'OFD 部件过大：{name}')
        return archive.read(name)

    def parse(archive, name):
        return ElementTree.fromstring(read(archive, name))

    def resources(archive, owner, document, tag):
        media = {}
        for reference in document.iterfind(f'.//{{*}}{tag}'):
            if not reference.text:
                continue
            path = resolve(owner, reference.text.strip())
            resource = parse(archive, path)
            base = resource.get('BaseLoc', '').strip('/')
            for image in resource.iterfind('.//{*}MultiMedia'):
                filename = image.findtext('{*}MediaFile', '').strip()
                if image.get('Type') == 'Image' and image.get('ID') and filename:
                    media[image.get('ID')] = resolve(path, f'{base}/{filename}' if base else filename)
        return media

    def bitmaps(archive, page, media, index):
        from PIL import Image, ImageOps

        output = []
        for image in page.iterfind('.//{*}ImageObject'):
            name = media.get(image.get('ResourceID'))
            if not name:
                continue
            destination = image_dir / f'第{index}页_图{len(output) + 1}.png'
            image_dir.mkdir(parents=True, exist_ok=True)
            with Image.open(BytesIO(read(archive, name))) as original:
                with ImageOps.exif_transpose(original) as raster:
                    raster.thumbnail((4096, 4096))
                    with destination.open('xb') as stream:
                        raster.save(stream, format='PNG')
            output.append(str(destination))
        return output

    pages, images = [], []
    with ZipFile(path) as archive:
        for document in parse(archive, 'OFD.xml').findall('.//{*}DocRoot'):
            name = resolve('OFD.xml', document.text.strip())
            doc = parse(archive, name)
            media = {}
            if image_dir is not None:
                for tag in ('PublicRes', 'DocumentRes'):
                    media.update(resources(archive, name, doc, tag))
            for page in doc.findall('.//{*}Pages/{*}Page'):
                page_path = resolve(name, page.attrib['BaseLoc'])
                content = parse(archive, page_path)
                pages.append('\n'.join(''.join(item.itertext()) for item in content.iterfind('.//{*}TextCode')))
                if image_dir is not None:
                    page_media = media | resources(archive, page_path, content, 'PageRes')
                    images.append(bitmaps(archive, content, page_media, len(pages)))
    if not any(text.strip() for text in pages) and not any(images):
        raise ValueError('OFD 没有可读取的页面文字或位图。可用 --images-to 提取位图，或使用 OFD 阅读器查看票面')
    return {'pages': pages, **({'images': images} if image_dir is not None else {})}


def ofd_text(args):
    return read_ofd(args.input, args.images_to)


def main():
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')
    parser = argparse.ArgumentParser(description='本地发票整理')
    subcommands = parser.add_subparsers(required=True)
    for action in (scan, prepare, preview, finish, verify, begin, commit, ofd_text):
        command = subcommands.add_parser(action.__name__.replace('_', '-'))
        if action is not ofd_text:
            command.add_argument('--run', type=Path, required=True)
        command.set_defaults(action=action)
        if action in (scan, begin, ofd_text):
            command.add_argument('input', type=Path)
        if action is ofd_text:
            command.add_argument('--images-to', type=Path, help='从页面提取嵌入位图到本次运行的空目录')
        if action is scan:
            command.add_argument('--output-parent', type=Path)
        elif action is begin:
            command.add_argument('--mode', choices=('full', 'incremental'), required=True)
            command.add_argument('--workspace-root', type=Path, required=True)
            command.add_argument('--replace-full', action='store_true')
            command.add_argument('--restart', action='store_true')
        elif action is prepare:
            command.add_argument('--classification', type=Path, required=True)
        elif action is commit:
            command.add_argument('--parsed', type=Path, required=True)
        elif action is preview:
            command.add_argument('--parsed', type=Path, required=True)
            command.add_argument('--previous-workbook', type=Path, help='重跑时继承上一份工作簿的人工修改、备注和 Notes')
            command.add_argument('--review-compatible', action='store_true',
                                 help='生成现有 HTML 审核工作台支持的四表工作簿（仅适用于无非标准图片记录的批次）')
    args = parser.parse_args()
    if hasattr(args, 'run'):
        args.run = args.run.resolve()
    try:
        print(json.dumps(args.action(args), ensure_ascii=False, indent=2))
    except (OSError, ValueError, KeyError, TypeError, IndexError, ImportError, BadZipFile, ElementTree.ParseError) as error:
        parser.exit(1, f'发票整理失败: {error}\n')


if __name__ == '__main__':
    main()
