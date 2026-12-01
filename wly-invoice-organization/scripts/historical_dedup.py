"""Confirm and consolidate historical completed workbooks without changing any source."""

import argparse
from collections import defaultdict
from datetime import datetime
from decimal import Decimal
from hashlib import sha256
from io import BytesIO
import json
from math import isfinite
import os
from pathlib import Path
from posixpath import join, normpath
import re
import sys
from tempfile import TemporaryDirectory
from urllib.parse import unquote, urlsplit
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

import xlsxwriter

from business import BUSINESS_TYPE, UNDECIDED
from historical_template import APP_NS, APP_PROPERTIES, apply_template, verify_template
from invoice import (
    MAIN_NS as S, REL_ID, excel_lock_file, is_redirect, relationship_part, review_metadata,
    shared_strings, sheet_notes, sheet_relationships, workbook_group_selections, workbook_rows,
)
from workbook import (
    BATCH_NUMBER, BUYER_LAYOUT, CHECKBOX_INDEX, EDITABLE, GROUP_HISTORY, GROUP_NONE, INCLUDE,
    INCLUSION_VALUE, INVOICE_CHECKBOX, RECORD_GROUP, RECORD_LAYOUT, REPEAT, REVIEW, REVIEW_FIELDS,
    REVIEW_META_HEADERS, REVIEW_META_SHEET, REVIEW_STATES, SHEET_NAMES, UNKNOWN_BATCH,
    business_sheet, checkbox_value_column, detail_sheet, evidence_link_target, formats, group_choices,
    invoice_headers, summary_sheet, unclassified_sheet, write_checkbox_forms, write_group_choices,
)
from workbook_history import MONEY, Workbook, col, require, row_no
from workspace import FULL, INCREMENTAL, LAYOUTS, RUN, INCREMENTAL_RUN, VERSIONS, WORKBOOK, directory


OUTPUT = '历史去重结果'
SOURCE_SHEET = '汇总来源'
WORKBOOK_SOURCE = '来源工作簿编号'
SOURCE_HEADERS = (WORKBOOK_SOURCE, '是否基准文件', '来源 XLSX 文件名', '完整路径')
PROVENANCE = ((WORKBOOK_SOURCE, 18), ('原始行号', 14))
REQUIRED = ('记录编号', '发票号码', '项目名称', '价税合计（小写）', '源文件')
CORE = 'xl/workbook.xml'
EXCLUDED = {FULL, *LAYOUTS.values(), INCREMENTAL, VERSIONS, RUN, INCREMENTAL_RUN, OUTPUT,
            '已处理', '增量补录备份', '证据文件', 'evidence'}
READ_ERRORS = (OSError, BadZipFile, KeyError, ValueError, ET.ParseError)


def workbook_paths(paths):
    resolved = [path.expanduser().resolve() for path in paths]
    require(len(resolved) == len(set(resolved)), '来源清单包含同一绝对路径，请去重后重新确认')
    return resolved


def workspace_root(paths, explicit):
    if explicit is not None:
        return directory(explicit.expanduser().absolute())
    roots = set()
    for path in paths:
        task = path.parent.parent
        paired = any(path.parent.name == result and (task / original).is_dir()
                     for original, result in LAYOUTS.items())
        if (path.name != WORKBOOK or not paired or task.name in EXCLUDED
                or task.parent == Path(task.anchor) or task.parent == Path.home()
                or any(parent.name in EXCLUDED for parent in task.parents)):
            return None
        roots.add(task.parent)
    return roots.pop() if len(roots) == 1 else None


def scanned_paths(root):
    for task in sorted(root.iterdir(), key=lambda item: item.name.casefold()):
        if (task.name in EXCLUDED or task.name.startswith(('.', '~$'))
                or is_redirect(task) or not task.is_dir()):
            continue
        for name in LAYOUTS.values():
            folder = task / name
            if not folder.is_dir() or is_redirect(folder):
                continue
            # The managed final filename distinguishes the completed result from every staging file.
            workbook = folder / WORKBOOK
            if workbook.exists() or workbook.is_symlink():
                yield workbook


def open_invoice(archive):
    members = set(archive.namelist())
    require(len(archive.namelist()) == len(members), 'Excel 部件名称重复')
    doc = ET.fromstring(archive.read(CORE))
    visible = [node for node in doc.findall(f'{S}sheets/{S}sheet')
               if node.get('state', 'visible') == 'visible']
    names = tuple(node.get('name') for node in visible)
    require(SHEET_NAMES[2] in names, '缺少「标准发票明细」工作表')
    require(names in (SHEET_NAMES[:3], SHEET_NAMES[:4], SHEET_NAMES),
            '可见工作表不符合已知完成表结构')
    book_rels = sheet_relationships(archive, CORE)
    for node in visible:
        rel = book_rels[node.attrib[REL_ID]]
        target = rel['Target']
        part = target.lstrip('/') if target.startswith('/') else normpath(join('xl', target))
        require(rel['Type'].endswith('/worksheet') and rel.get('TargetMode') != 'External'
                and part in members, f'工作表部件缺失：{node.get("name")}')
        if node.get('name') == SHEET_NAMES[2]:
            invoice_part = part
    reference = visible[2].attrib[REL_ID]
    sheet = relationship_part(archive, CORE, book_rels, reference, 'worksheet')
    strings = shared_strings(archive)
    header = sheet.find(f'{S}sheetData/{S}row[@r="1"]')
    columns = {}
    if header is not None:
        grid = ET.Element(S + 'sheetData')
        grid.append(header)
        holder = ET.Element(S + 'worksheet')
        holder.append(grid)
        for column, field in workbook_rows(holder, strings)['1'].items():
            if field:
                require(field not in columns, f'表头重复：「{field}」')
                columns[field] = column
    missing = [field for field in REQUIRED if field not in columns]
    require(not missing, '必需表头缺失：' + '、'.join(missing))
    return invoice_part, sheet, strings, columns


def inspect(path, load=None):
    try:
        require(path.suffix.lower() == '.xlsx' and not excel_lock_file(path) and not is_redirect(path),
                '请使用普通完成表 XLSX')
        with ZipFile(path) as archive:
            invoice = open_invoice(archive)
            return load(path, archive, *invoice) if load else {'path': str(path), 'name': path.name}
    except READ_ERRORS as error:
        raise ValueError(f'{path}：{error}') from error


def confirmation(paths):
    return sha256(json.dumps(list(map(str, paths)), ensure_ascii=False).encode()).hexdigest()


def candidates(paths, scan=False, explicit_root=None):
    paths = workbook_paths(paths)
    if scan:
        require(len(paths) == 1, '只有单文件同意去重后才能自动索引')
        inspect(paths[0])
    root = workspace_root(paths, explicit_root)
    if scan and root is None:
        return {'status': 'requires_workspace_root'}
    selected, rejected = [], []
    discovered = scanned_paths(root) if scan else ()
    for path in dict.fromkeys((*paths, *discovered)):
        try:
            if scan and path.is_relative_to(root):
                excluded = EXCLUDED - set(LAYOUTS.values())
                require(not (set(path.relative_to(root).parts[:-1]) & excluded),
                        f'{path}：位于历史结果、备份、原件或处理中间目录')
            selected.append(inspect(path))
        except ValueError as error:
            rejected.append({'path': str(path), 'reason': str(error)})
    return {
        'status': 'confirm_candidates', 'workspace_root': str(root) if root else None,
        'candidates': [{'index': index, **item} for index, item in enumerate(selected, 1)],
        'rejected': rejected, 'confirmation': confirmation([item['path'] for item in selected]),
    }


def link_path(target):
    require(target and not re.search(r'%(?![a-fA-F0-9]{2})', target), '没有可解析的文件超链接')
    raw = unquote(target).replace(chr(92), '/')
    if raw.lower().startswith('file:'):
        uri = urlsplit(target.replace(chr(92), '/'))
        require(not (uri.query or uri.fragment), '文件链接含有锚点或查询参数')
        remote = uri.netloc if uri.netloc.lower() != 'localhost' else ''
        raw = ('//' + remote if remote else '') + unquote(uri.path)
        if re.match(r'^/[a-zA-Z]:/', raw):
            raw = raw[1:]
    elif not re.match(r'^[a-zA-Z]:/', raw):
        require(not re.match(r'^[a-zA-Z][a-zA-Z0-9+.-]*:', raw), '证据链接不是本地文件')
    path = Path(raw)
    require(not path.drive or path.is_absolute(), '证据链接不是完整绝对路径')
    return path


def local_link(target, directory_path, hyperlink_base=None):
    path = link_path(target)
    if hyperlink_base and not path.is_absolute():
        directory_path = directory_path / link_path(hyperlink_base)
    resolved = (directory_path / path).resolve(strict=True)
    require(resolved.is_file(), '链接目标不是文件')
    return resolved


def output_link(path, output, root):
    if path.is_relative_to(root):
        return Path(os.path.relpath(path, output)).as_posix()
    return path.as_posix()


def read_source(path, archive, part, page, strings, columns):
    rows = workbook_rows(page, strings)
    cells = {cell.get('r'): cell for cell in page.iter(S + 'c')}
    rels = sheet_relationships(archive, part)
    notes_by_row = defaultdict(dict)
    by_column = {value: field for field, value in columns.items()}
    for address, note in sheet_notes(archive, part, rels, with_authors=True).items():
        if col(address) in by_column:
            notes_by_row[row_no(address)][by_column[col(address)]] = note
    links = {node.get('ref'): node for node in page.findall(f'{S}hyperlinks/{S}hyperlink')}
    hyperlink_base = (ET.fromstring(archive.read(APP_PROPERTIES)).findtext(APP_NS + 'HyperlinkBase')
                      if APP_PROPERTIES in archive.namelist() else None)
    # These worksheet parts provide invoice UI state only. Other business rows are never imported.
    selections = workbook_group_selections(archive, strings) if RECORD_GROUP in columns else {}
    flags = review_metadata(archive, strings)
    records = []
    for index, values in sorted(rows.items(), key=lambda item: int(item[0])):
        row = int(index)
        if row == 1:
            continue
        data = {field: values.get(column) for field, column in columns.items()}
        address = columns['源文件'] + index
        if not any(value is not None for field, value in data.items() if not field.endswith('控件值')
                   ) and row not in notes_by_row and address not in links:
            continue
        record_id = data['记录编号']
        require(record_id, f'「标准发票明细」第 {row} 行缺少记录编号')

        def value(field, at=index, *, literal=False):
            column = columns.get(field, '')
            cell = cells.get(column + str(at))
            saved = rows.get(str(at), {}).get(column)
            if cell is None or (literal and cell.find(S + 'f') is not None):
                return None
            return saved == '1' if cell.get('t') == 'b' and saved in ('0', '1') else None

        def control(field):
            position = data.get(CHECKBOX_INDEX)
            if position and position.isdecimal() and checkbox_value_column(field) in columns:
                return value(checkbox_value_column(field), int(position) + 1, literal=True)
            return value(field, literal=True)

        for field in MONEY & data.keys():
            column = columns[field]
            if data[field] is not None and cells[column + index].get('t', 'n') == 'n':
                data[field] = float(data[field])
                require(isfinite(data[field]), f'「标准发票明细」第 {row} 行「{field}」无效')
        for field in ('初始是否计入', '初始是否为替票'):
            if field in data:
                data[field] = value(field, literal=True)

        included = control(INCLUDE)
        if group := data.get(RECORD_GROUP):
            selection = selections.get(group)
            if selection == GROUP_NONE or (selection is None and group in selections):
                included = False
            elif selection and selection != GROUP_HISTORY:
                included = selection == record_id
            elif not selection:
                included = None
        elif '统计计入' in columns and included is None:
            included = {'是': True, '否': False}.get(data['统计计入'])
        elif included is None:
            included = value(INCLUSION_VALUE)
        replacement = control(INVOICE_CHECKBOX)
        if replacement is None and data.get(INVOICE_CHECKBOX) in ('是', '否'):
            replacement = data[INVOICE_CHECKBOX] == '是'
        data[INVOICE_CHECKBOX] = replacement if replacement is not None else False
        evidence, error = None, None
        try:
            link = links.get(address)
            rel = rels.get(link.get(REL_ID), {}) if link is not None else {}
            require(rel.get('Type', '').endswith('/hyperlink') and rel.get('TargetMode') == 'External'
                    and not link.get('location'), '源文件没有有效的外部文件链接')
            evidence = local_link(rel.get('Target'), path.parent, hyperlink_base)
        except (OSError, RuntimeError, ValueError) as exception:
            error = str(exception)
        records.append({'cells': data, 'historical': included, 'evidence': evidence, 'error': error,
                        'notes': notes_by_row[row], 'unknown': flags.get(('invoice', record_id), []),
                        'row': row, 'original_headers': columns})
    # A dangling group control does not prove that the user chose to exclude the entire group.
    members = defaultdict(set)
    for record in records:
        if group := record['cells'].get(RECORD_GROUP):
            members[group].add(record['cells']['记录编号'])
    for record in records:
        group = record['cells'].get(RECORD_GROUP)
        if group in selections and selections[group] not in (None, GROUP_NONE, GROUP_HISTORY) and (
                selections[group] not in members[group]):
            record['historical'] = None
    return records


def workbook_source_id(index):
    return f'XLSX-{index:03}'


def consolidate(sources, output, root, version):
    layout = invoice_headers(version, True)
    records, by_number, groups, defaults, unavailable = [], defaultdict(list), [], [], []
    for source_index, (path, source) in enumerate(sources, 1):
        for record in source:
            row, data = record['row'], record['cells']
            origin = {'path': str(path), 'row': row}
            data.update({'记录编号': f'INV-{len(records) + 1:03}', WORKBOOK_SOURCE: workbook_source_id(source_index),
                         '原始行号': row, RECORD_GROUP: None})
            number = data['发票号码']
            data[REPEAT] = '非重复' if number and number.strip() else '待判断'
            if data[REPEAT] == '非重复':
                by_number[number].append(record)
            data[BUSINESS_TYPE] = data.get(BUSINESS_TYPE) or UNDECIDED
            data[BATCH_NUMBER] = (data.get(BATCH_NUMBER) if re.fullmatch(r'第[1-9]\d*批', data.get(BATCH_NUMBER) or '')
                                  else UNKNOWN_BATCH)
            data[REVIEW] = data.get(REVIEW) or REVIEW_STATES[0]
            require(data[REVIEW] in REVIEW_STATES, f'{path} 第 {row} 行人工审核状态无效：{data[REVIEW]}')
            for field in layout:
                data.setdefault(field, None)
            if record['error']:
                unavailable.append({**origin, 'reason': record['error']})
            rendered_link = output_link(record['evidence'], output, root) if record['evidence'] else ''
            record.update({'order': None, 'index': 1, 'origin': origin, 'source': {'path': rendered_link},
                           'entry': {'edits': {'1': {'notes': record['notes'], 'preserve_notes': True}}, 'issues': []}})
            record['unknown'] = [flag for flag in record['unknown']
                                 if REVIEW_FIELDS['invoice'][flag] in layout]
            records.append(record)

    for number, members in by_number.items():
        if len(members) < 2:
            continue
        group = f'DUP-{len(groups) + 1:03}'
        selected = next((record for record in members if record['historical'] is True), None)
        if selected is None and not all(record['historical'] is False for record in members):
            selected = members[0]
            defaults.append({'group': group, 'number': number, **selected['origin']})
        for record in members:
            record['cells'].update({INCLUDE: record is selected, RECORD_GROUP: group, REPEAT: f'重复组 {group}'})
        groups.append({'id': group, 'kind': 'invoice', 'record_count': len(members),
                       'members': [record['cells']['记录编号'] for record in members], 'conflict_reasons': []})
    for record in records:
        data = record['cells']
        if not data[RECORD_GROUP]:
            data[INCLUDE] = record['historical'] is not False
            if record['historical'] is None:
                defaults.append(record['origin'])
        for field, baseline in EDITABLE['invoice'].items():
            if baseline == '初始是否计入':
                if data.get(baseline) is None:
                    data[baseline] = record['historical'] if record['historical'] is not None else data[INCLUDE]
            elif field == INVOICE_CHECKBOX and baseline not in record['original_headers']:
                # An existing blank baseline is intentional and must be retained.
                data[baseline] = data[field]
    return records, groups, defaults, unavailable


def write_source_sheet(ws, sources, output, root, fs):
    detail_sheet(ws, SOURCE_HEADERS, (18, 16, 40, 85), sources, 'HistoricalSources', 0, fs, {}, {})
    for row, (path, _) in enumerate(sources, 1):
        ws.write_string(row, 0, workbook_source_id(row), fs['detail_text'])
        ws.write_string(row, 1, '是' if row == 1 else '否', fs['detail_text'])
        target = evidence_link_target(output_link(path, output, root))
        require(ws.write_url(row, 2, 'external:' + target, fs['url'], path.name) == 0,
                f'无法创建来源 XLSX 超链接：{path}')
        ws.write_string(row, 3, str(path), fs['detail_text'])


def render(sources, records, groups, output, root, version, keep_meta):
    files = [{'id': record['cells']['记录编号'], 'evidence': record['source']['path'],
              'evidence_failed': record['error'] is not None, 'issues': [], 'kind': 'invoice'} for record in records]
    result = {'input': str(root), 'layout_version': version, 'groups': groups, 'files': files, 'record_groups': groups}
    choices = group_choices({'records': {'invoice': records}, 'result': result})
    with BytesIO() as template, BytesIO() as converted:
        with xlsxwriter.Workbook(template, {'strings_to_formulas': False, 'strings_to_urls': False}) as book:
            book.set_calc_mode('auto')
            fs = formats(book)
            summary, screenshot, invoice, unclassified, nonstandard, source_sheet = (
                book.add_worksheet(name) for name in (*SHEET_NAMES, SOURCE_SHEET))
            business_sheet(screenshot, [], fs, 'screenshot', version, True, [], native_group_checks=True)
            business_sheet(nonstandard, [], fs, 'nonstandard', version, True, [], native_group_checks=True)
            unclassified_sheet(unclassified, [], fs)
            invoices = business_sheet(invoice, records, fs, 'invoice', version, True, choices, PROVENANCE,
                                      native_group_checks=True)
            summary_sheet(summary, result, [], invoices, fs, native_group_checks=True)
            write_group_choices(summary, choices, fs)
            write_source_sheet(source_sheet, sources, output, root, fs)
            metadata = [(record['cells']['记录编号'], ','.join(record['unknown']))
                        for record in records if record['unknown']]
            if keep_meta or metadata:
                ws = book.add_worksheet(REVIEW_META_SHEET)
                ws.hide()
                ws.write_row(0, 0, ('版本', '1'))
                ws.write_row(1, 0, REVIEW_META_HEADERS)
                for row, (identifier, flags) in enumerate(metadata, 2):
                    ws.write_row(row, 0, ('invoice', identifier, flags))
        write_checkbox_forms(template, converted)
        return converted.getvalue()


def metrics(records, groups):
    invoices = [record['cells'] for record in records]
    selected = [data for data in invoices if data[INCLUDE]]
    amount = '价税合计（小写）'

    def total(rows):
        return sum((Decimal(str(data[amount])) for data in rows if isinstance(data[amount], (int, float))), Decimal(0))

    return {
        'invoice_rows': len(invoices), 'duplicate_groups': len(groups),
        'duplicate_rows': sum(group['record_count'] for group in groups),
        'included_rows': len(selected), 'included_amount': str(total(selected)),
        'replacement_amount': str(total([data for data in selected if data[INVOICE_CHECKBOX]])),
        'regular_amount': str(total([data for data in selected if not data[INVOICE_CHECKBOX]])),
        'blank_numbers': sum(not (data['发票号码'] or '').strip() for data in invoices),
    }


def verify_output(path, donor, records, sources, totals, output):
    pages = verify_template(path.read_bytes(), donor)
    require(tuple(name for name, page in pages.items() if page['visible']) == (*SHEET_NAMES, SOURCE_SHEET),
            '输出的六张可见工作表顺序错误')
    source_sheet, invoice = pages[SOURCE_SHEET], pages[SHEET_NAMES[2]]
    rows = invoice['rows']
    columns = {field: column for column, field in rows['1'].items() if field}
    readonly = {columns[INCLUDE] + str(row) for row, record in enumerate(records, 2)
                if record['cells'][RECORD_GROUP]}
    require(invoice['disabled_controls'] == readonly
            and all(invoice['controls'].get(ref) in invoice['formulas'] for ref in readonly),
            '重复组的「是否计入」必须为链接计入公式的只读复选框')
    for row, (source, _) in enumerate(sources, 2):
        require(source_sheet['rows'][str(row)] == {
            'A': workbook_source_id(row - 1), 'B': '是' if row == 2 else '否', 'C': source.name, 'D': str(source),
        } and local_link(source_sheet['links'][f'C{row}'], output) == source, f'来源 XLSX 追溯验证失败：{source}')
    require(len(source_sheet['links']) == len(sources), '来源 XLSX 链接数量错误')
    for row, record in enumerate(records, 2):
        data = record['cells']
        require(all(rows[str(row)].get(columns[field]) == str(data[field]) for field, _ in PROVENANCE),
                f'「标准发票明细」第 {row} 行的来源工作簿编号或原始行号错误')
        ref = columns['源文件'] + str(row)
        if record['evidence']:
            require(ref in invoice['links'] and local_link(invoice['links'][ref], output) == record['evidence'],
                    f'「标准发票明细」{ref} 的证据链接失效')
        else:
            require(ref not in invoice['links'] and rows[str(row)][columns['源文件']] == '证据不可用',
                    f'「标准发票明细」{ref} 的不可用证据标记错误')
    summary = pages[SHEET_NAMES[0]]['rows']
    for name, col_key, row in [('invoice_rows', 'R', 29), ('duplicate_groups', 'L', 30), ('duplicate_rows', 'L', 31),
                               ('included_rows', 'R', 13), ('included_amount', 'R', 18),
                               ('included_amount', 'A', 10), ('replacement_amount', 'R', 16),
                               ('regular_amount', 'R', 17)]:
        require(abs(Decimal(summary[str(row)][col_key]) - Decimal(totals[name])) < Decimal('0.000001'),
                f'「统计总览」{col_key}{row} 与合并数据不符')
    for col_key, row in [('H', row) for row in (*range(13, 20), 23, 24)] + [('R', 28), ('R', 30), ('I', 10)]:
        require(Decimal(summary[str(row)][col_key]) == 0, f'「统计总览」{col_key}{row} 图片统计未归零')


def publish(temp, output, now):
    stem = now.strftime('历史发票汇总_%Y%m%d_%H%M%S')
    sequence = 1
    while True:
        path = output / (stem + (f'_{sequence}' if sequence > 1 else '') + '.xlsx')
        try:
            if os.name == 'nt':
                temp.rename(path)
            else:
                os.link(temp, path)
            return path
        except FileExistsError:
            sequence += 1


def file_stamp(path):
    try:
        info = path.stat()
        return info.st_dev, info.st_ino, info.st_size, info.st_mtime_ns
    except OSError as error:
        raise ValueError(f'来源无法访问：{path}。{error}') from error


def generate(paths, base, confirmed, explicit_root=None, *, now=None):
    paths = workbook_paths(paths)
    require(confirmed == confirmation(paths), '来源清单或顺序已变化，请重新展示并确认清单')
    base = base.expanduser().resolve()
    require(base in paths, f'基准工作簿不在已确认的来源清单：{base}')
    root = workspace_root(paths, explicit_root)
    if root is None:
        return {'status': 'requires_workspace_root'}
    ordered = [base, *(path for path in paths if path != base)]
    validated = ['已确认来源路径及顺序']
    stage = '读取来源'
    try:
        snapshots = {path: file_stamp(path) for path in ordered}
        sources = [(path, inspect(path, read_source)) for path in ordered]
        validated.append('来源工作簿及发票明细')
        stage = '核验基准模板'
        try:
            template = Workbook(base.read_bytes())
            require(REVIEW in template.sheets['invoice'].columns, '缺少审核功能结构')
        except Exception as error:
            raise ValueError(f'{base}：{error}。请从已确认清单重新选择基准工作簿') from error
        version = BUYER_LAYOUT if INCLUSION_VALUE in template.sheets['invoice'].columns else RECORD_LAYOUT
        validated.append('基准表格、公式及复选框')
        stage = '生成工作簿'
        output = directory(root / OUTPUT, required=False)
        records, groups, defaults, unavailable = consolidate(sources, output, root, version)
        totals = metrics(records, groups)
        donor = render(sources, records, groups, output, root, version, any(
            node.get('name') == REVIEW_META_SHEET for node in template.doc.iter(S + 'sheet')))
        data = apply_template(template, donor)
        output.mkdir(exist_ok=True)
        with TemporaryDirectory(prefix='.历史去重-', dir=output) as temporary:
            draft = Path(temporary) / '待验证.xlsx'
            draft.write_bytes(data)
            stage = '验证工作簿'
            verify_output(draft, donor, records, sources, totals, output)
            for source, stamp in snapshots.items():
                require(file_stamp(source) == stamp, f'来源在本次生成期间已变更：{source}。请重新确认')
            validated.append('输出结构、公式、控件、追溯、证据链接及统计')
            stage = '发布工作簿'
            path = publish(draft, output, now or datetime.now())
    except Exception as error:
        return {'status': 'failed', 'stage': stage, 'reason': str(error), 'base': str(base),
                'validated': validated, 'published': False}
    return {'status': 'published', 'output': str(path), 'base': str(base), **totals,
            'source_count': len(sources),
            'sources': [{'path': str(source), 'rows': len(rows)} for source, rows in sources],
            'source_links_verified': len(sources), 'evidence_links_verified': len(records) - len(unavailable),
            'evidence_unavailable': unavailable, 'default_inclusion': defaults}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest='command', required=True)
    identify = commands.add_parser('identify')
    identify.add_argument('path', type=Path)
    select = commands.add_parser('candidates')
    select.add_argument('paths', type=Path, nargs='+')
    select.add_argument('--scan', action='store_true')
    select.add_argument('--workspace-root', type=Path)
    merge = commands.add_parser('generate')
    merge.add_argument('paths', type=Path, nargs='+')
    merge.add_argument('--base', type=Path, required=True)
    merge.add_argument('--confirmed', required=True)
    merge.add_argument('--workspace-root', type=Path)
    args = parser.parse_args()
    try:
        if args.command == 'identify':
            result = {'status': 'ask_historical_dedup', **inspect(workbook_paths([args.path])[0])}
        elif args.command == 'candidates':
            result = candidates(args.paths, args.scan, args.workspace_root)
        else:
            result = generate(args.paths, args.base, args.confirmed, args.workspace_root)
    except READ_ERRORS as error:
        result = {'status': 'failed', 'stage': args.command, 'reason': str(error), 'published': False}
    print(json.dumps(result, ensure_ascii=False))
    return int(result['status'] == 'failed')


if __name__ == '__main__':
    sys.exit(main())
