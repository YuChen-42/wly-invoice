import argparse
from collections import Counter, defaultdict
from decimal import Decimal, InvalidOperation
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import sys
from tempfile import TemporaryDirectory
from xml.etree import ElementTree
from zipfile import ZipFile


OUTPUT = '发票整理结果'
WORKBOOK = '发票汇总.xlsx'
EVIDENCE = {'screenshot': '图片截图', 'invoice': '标准发票'}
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
    missing = expected - records.keys()
    extra = records.keys() - expected
    if missing or extra:
        raise ValueError(f'记录 ID 不匹配，缺失 {sorted(missing)}，额外 {sorted(extra)}')
    if any(not isinstance(record, dict) for record in records.values()):
        raise ValueError('每个 ID 对应的值必须是对象')
    return records


def label(value, field):
    if value is None:
        return None
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f'{field} 必须是非空字符串或 null')
    return value.strip()


def prepare(args):
    target = args.run / 'prepared.json'
    if target.exists():
        return read_json(target)
    manifest = read_json(args.run / 'manifest.json')
    entries = [entry for entry in manifest['files'] if entry['candidate']]
    classes = checked_mapping(args.classification, {entry['id'] for entry in entries})
    for entry in entries:
        record = classes[entry['id']]
        kind = record.get('kind')
        allowed = {'invoice', 'unclassified'}
        if entry['ext'] in IMAGES:
            allowed.add('screenshot')
        if kind not in allowed:
            raise ValueError(f"{entry['id']} 的分类不适用")
        entry['kind'] = kind
        if kind == 'unclassified':
            entry['issue'] = label(record.get('reason'), 'reason') or '无法分类'

    source = Path(manifest['input'])
    for entry in entries:
        if entry['kind'] == 'screenshot':
            try:
                entry['sha256'] = digest(input_file(source, entry))
            except (ValueError, OSError) as error:
                entry['issue'] = f'截图哈希失败: {error}'
    save_json(target, manifest)
    return manifest


def amount(value):
    if value is None:
        return None
    if isinstance(value, bool) or not isinstance(value, (str, int, float)):
        raise ValueError('金额必须是十进制数字或 null')
    try:
        number = Decimal(str(value))
        if (not number.is_finite() or abs(number) >= 10 ** 13
                or number != number.quantize(Decimal('0.01'))):
            raise ValueError('金额超出 Excel 可精确表示的分位范围')
    except InvalidOperation as error:
        raise ValueError('无法读取金额') from error
    return format((number or Decimal(0)).quantize(Decimal('0.01')), 'f')


def parse_record(entry, record):
    reason = label(record.get('reason'), 'reason')
    if reason:
        entry['issues'].append(reason)
    if entry['kind'] == 'screenshot':
        entry['platform'] = label(record.get('platform'), 'platform') or '待识别平台'
        if entry['platform'] == '待识别平台':
            entry['issues'].append('平台待识别')
        orders = record.get('orders')
        if orders is None:
            entry['orders'] = None
            entry['issues'].append('截图内容待人工拆分')
            return
        if not isinstance(orders, list) or not orders:
            raise ValueError('orders 必须为非空订单列表或 null')
        entry['orders'] = []
        for index, order in enumerate(orders, 1):
            if not isinstance(order, dict):
                raise ValueError('订单必须是对象')
            parsed = {'amount': amount(order.get('amount')),
                      'boundary': label(order.get('boundary'), 'boundary'),
                      'reason': label(order.get('reason'), 'reason')}
            entry['orders'].append(parsed)
            if parsed['amount'] is None or parsed['reason']:
                entry['issues'].append(f"订单 {index}: {parsed['reason'] or '金额待人工核实'}")
        return
    entry['number'] = label(record.get('number'), '发票号码')
    items = record.get('items')
    if items is not None and (
        not isinstance(items, list) or not items or any(not label(item, '项目名称') for item in items)
    ):
        raise ValueError('items 必须是非空项目名称列表或 null')
    entry['items'] = [item.strip() for item in items] if items else None
    entry['amount'] = amount(record.get('amount'))
    for key, field in [('number', '发票号码'), ('items', '项目名称'), ('amount', '价税合计')]:
        if entry[key] is None:
            entry['issues'].append(f'{field}待人工核实')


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
        elif names[name.casefold()] > 1:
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
            entry['issues'].append(f'证据复制失败: {error}')


def conflict_reasons(kind, members):
    if kind == 'invoice':
        fields = {'items': '项目名称不一致', 'amount': '价税合计金额不一致'}
        return [reason for field, reason in fields.items()
                if any(member[field] != members[0][field] for member in members[1:])]

    platforms = {member['platform'] for member in members} - {'待识别平台'}
    reasons = ['平台识别不一致'] if len(platforms) > 1 else []
    orders = [member['orders'] for member in members]
    counts = {None if rows is None else len(rows) for rows in orders}
    if len(counts) > 1:
        return [*reasons, '订单数量或拆分状态不一致']
    if orders[0] is None:
        return reasons
    if any([row['boundary'] for row in rows] != [row['boundary'] for row in orders[0]]
           for rows in orders[1:]):
        reasons.append('订单拆分边界不一致')
    if any([row['amount'] for row in rows] != [row['amount'] for row in orders[0]]
           for rows in orders[1:]):
        reasons.append('对应订单实付金额不一致')
    return reasons


def row_count(entry):
    return len(entry.get('orders') or [None])


def duplicate_groups(files):
    partitions = defaultdict(list)
    for entry in files:
        if key := entry.get('sha256') or entry.get('number'):
            partitions[(entry['kind'], key)].append(entry)
    groups = []
    for (kind, _), members in partitions.items():
        if len(members) < 2:
            continue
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
    files = result['files']
    kept = [entry for entry in files if not entry.get('removed')]
    included = [order for entry in kept
                if entry.get('orders') and entry.get('representative', True)
                for order in entry['orders']]
    return {
        'workbook': str(Path(result['output']) / WORKBOOK),
        'phase': result['phase'],
        'deduplication': result.get('decision'),
        'source_count': len(files),
        'screenshot_rows': sum(row_count(entry) for entry in kept if entry.get('kind') == 'screenshot'),
        'counted_orders': len(included),
        'invoice_rows': sum(entry.get('kind') == 'invoice' for entry in kept),
        'unique_invoice_numbers': len({entry['number'] for entry in kept if entry.get('number')}),
        'amounts_to_review': sum(order['amount'] is None for order in included),
        'substitution_status_unselected': len(included),
        'duplicate_groups': result['groups'],
        'files': [
            {'id': entry['id'], 'source': entry['path'],
             'status': ('已去重' if entry.get('removed') else '待核实' if entry['issues']
                        and entry.get('evidence') else '处理异常' if entry['issues'] else '已处理'),
             'issues': entry['issues'],
             'evidence': None if entry.get('removed') else entry.get('evidence')}
            for entry in files
        ],
    }


def verify_workbook(workbook, evidence_root, result):
    from workbook import evidence_link_target

    expected = Counter()
    for entry in result['files']:
        if entry.get('evidence') and not entry.get('removed'):
            safe_evidence(evidence_root, entry['evidence'])
            expected[evidence_link_target(entry['evidence'])] += row_count(entry)
    actual = Counter()
    main_ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    rel_attr = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
    with ZipFile(workbook) as archive_file:
        for sheet, name in enumerate(('统计总览', '截图订单明细', '标准发票明细'), 1):
            doc = ElementTree.fromstring(archive_file.read(f'xl/worksheets/sheet{sheet}.xml'))
            formulas = doc.findall(f'.//{main_ns}f')
            if any('[@[' in (formula.text or '') for formula in formulas):
                raise ValueError(f'{name} 含有 Excel 无法读取的表格公式简写')
            if sheet == 1:
                if not formulas:
                    raise ValueError('总览统计公式缺失')
                continue
            if not doc.findall(f'.//{main_ns}tablePart'):
                raise ValueError(f'{name} 缺少 Excel 表格')
            if sheet == 2 and not doc.findall(f'.//{main_ns}dataValidation'):
                raise ValueError('替票状态下拉框缺失')
            links = doc.findall(f'.//{main_ns}hyperlink')
            if links:
                raw = archive_file.read(f'xl/worksheets/_rels/sheet{sheet}.xml.rels')
                targets = {item.attrib['Id']: item.attrib for item in ElementTree.fromstring(raw)
                           if item.get('TargetMode') == 'External'
                           and item.get('Type', '').endswith('/hyperlink')}
                for link in links:
                    if link.get('location') or link.get(rel_attr) not in targets:
                        raise ValueError(f'{name} 的证据链接必须指向外部文件路径')
                    target = targets[link.attrib[rel_attr]]['Target'].replace('\\', '/')
                    actual[target] += 1
        doc = ElementTree.fromstring(archive_file.read('xl/workbook.xml'))
        sheets = doc.findall(f'.//{main_ns}sheet')
        if [sheet.attrib['name'] for sheet in sheets if sheet.get('state', 'visible') == 'visible'] != [
            '统计总览', '截图订单明细', '标准发票明细'
        ]:
            raise ValueError('可见工作表不符合 Excel 设计')
    if actual != expected:
        raise ValueError(f'工作簿链接与归档副本不匹配: {actual - expected}, {expected - actual}')


def preview(args):
    from workbook import write_workbook

    target = args.run / 'result.json'
    if target.exists():
        return report(read_json(target))
    result = read_json(args.run / 'prepared.json')
    output = Path(result['output'])
    if output.exists() or output.is_symlink():
        raise ValueError('结果目录已存在')
    files = result['files']
    payload = checked_mapping(args.parsed, {row['id'] for row in files if row.get('kind') in EVIDENCE})
    for entry in files:
        entry['issues'] = [entry['issue']] if 'issue' in entry else []
        if entry['id'] in payload:
            try:
                parse_record(entry, payload[entry['id']])
            except ValueError as error:
                raise ValueError(f"{entry['id']}: {error}") from error

    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(prefix='.发票预览-', dir=output.parent) as temp:
        staging = Path(temp) / OUTPUT
        archive(result, staging)
        result.update(groups=duplicate_groups(files), phase='preview')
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
                entry['issues'].append(f'证据无法验证: {error}')
                entry.pop('evidence')
    for group_id, group in groups.items():
        group['removed_records'] = group['removed_evidence'] = 0
        if args.decision != 'deduplicate' or not group['removable_evidence']:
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


def verify(args):
    result = read_json(args.run / 'result.json')
    output = Path(result['output'])
    verify_workbook(output / WORKBOOK, output, result)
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
        elif action is finish:
            command.add_argument('--decision', choices=('keep', 'deduplicate'), required=True)
    args = parser.parse_args()
    args.run = args.run.resolve()
    try:
        print(json.dumps(args.action(args), ensure_ascii=False, indent=2))
    except (OSError, ValueError, KeyError, TypeError, ImportError) as error:
        parser.exit(1, f'发票整理失败: {error}\n')


if __name__ == '__main__':
    main()
