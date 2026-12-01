from collections import Counter
from datetime import datetime
from decimal import Decimal
from hashlib import sha256
from io import BytesIO
from pathlib import Path, PurePosixPath
from tempfile import TemporaryFile
from xml.etree import ElementTree
from zipfile import ZIP_DEFLATED, ZipFile

from xlsxwriter.utility import xl_col_to_name, xl_rowcol_to_cell

import xlsxwriter

from business import BUSINESS_TYPE, BUSINESS_TYPES, IMAGE_KINDS, UNDECIDED


SCREEN = ('记录编号', '来源文件编号', '平台名称', '订单拆分状态', '实际支付金额',
          '金额识别状态', '替票状态', '是否重复', '重复组编号', '重复处理结果',
          '统计计入', '源文件', '初始平台', '初始金额', '拆分来源计数', '待识别来源计数')
SCREEN_ORDER_NAMES = ('店铺名称', '商品名称')
INVOICE = ('记录编号', '发票号码', '项目名称', '价税合计（小写）', '解析状态',
           '是否重复', '重复组编号', '重复处理结果', '源文件', '初始号码',
           '初始项目', '初始合计', '号码计数', '归档时重复组', '发票号码键')
INVOICE_CHECKBOX = '是否为替票'
INVOICE_BASELINE = '初始是否为替票'
INVOICE_SOURCE = '来源匹配键'
INVOICE_SUMMARY_LAYOUT = 5
UNCLASSIFIED = ('来源文件编号', '原始文件名', '文件格式', '文件大小', '分类状态', '异常原因', '源文件')
SHEET_NAMES = ('统计总览', '截图订单明细', '标准发票明细', '待分类文件', '非标准图片明细')
DETAIL_SHEETS = {'screenshot': SHEET_NAMES[1], 'invoice': SHEET_NAMES[2], 'nonstandard': SHEET_NAMES[4]}
IMAGE_TABLES = {'screenshot': 'ScreenshotRows', 'nonstandard': 'NonstandardRows'}
MANUAL_LAYOUT = 6
REVIEW_LAYOUT = 7
REVIEW_V1_2_LAYOUT = 8
BUSINESS_LAYOUT = 9
BUSINESS_REVIEW_LAYOUT = 10
RECORD_LAYOUT = 11
BUYER_LAYOUT = 12
BUYER = '购买方名称'
BUYER_BASELINE = '初始购买方名称'
INCLUDE = '是否计入'
INCLUSION_VALUE = '计入统计值'
GROUP_CHECK_OFF, GROUP_CHECK_ON = '☐', '☑'
REPEAT = '重复标识'
BATCH_NUMBER = '录入批次'
UNKNOWN_BATCH = '历史批次未知'
RECORD_GROUP = '重复记录组'
DUPLICATE_ISSUE = '重复核验'
GROUP_HEADER_ROW = 41
GROUP_NONE = '全部不计入'
GROUP_HISTORY = '保留历史计入'
REMARK = '备注'
ROW_KEY = '行匹配键'
CHECKBOX_INDEX = '控件序号'
REVIEW = '人工审核情况'
REVIEW_META_SHEET = '_HTML_Review'
REVIEW_META_HEADERS = ('工作表类型', '记录编号', '无法确定字段')
REVIEW_STATES_V1_1 = ('未审核', '核对无误', '修改后确认', '核对完成（存在无法确定项）', '修改后确认（存在无法确定项）')
REVIEW_STATES = (*REVIEW_STATES_V1_1, '审核不通过')
SCREEN_VISIBLE = (INCLUDE, *SCREEN_ORDER_NAMES, BUSINESS_TYPE, *SCREEN[:7], REPEAT, REMARK, '源文件')
INVOICE_VISIBLE = (INCLUDE, *INVOICE[:3], BUSINESS_TYPE, *INVOICE[3:5], INVOICE_CHECKBOX, REPEAT, REMARK, '源文件')
SCREEN_BASELINES = {INCLUDE: '初始是否计入', '店铺名称': '初始店铺', '商品名称': '初始商品',
                    '平台名称': '初始平台', '实际支付金额': '初始金额', '替票状态': '初始替票状态',
                    REMARK: '初始备注', BUSINESS_TYPE: '初始业务类型'}
INVOICE_BASELINES = {INCLUDE: '初始是否计入', '发票号码': '初始号码', '项目名称': '初始项目',
                     '价税合计（小写）': '初始合计', INVOICE_CHECKBOX: INVOICE_BASELINE, REMARK: '初始备注',
                     BUSINESS_TYPE: '初始业务类型'}
SCREEN_HEADERS = (*SCREEN_VISIBLE, *SCREEN_BASELINES.values(), ROW_KEY, CHECKBOX_INDEX,
                  '拆分来源计数', '待识别来源计数')
INVOICE_HEADERS = (*INVOICE_VISIBLE, *INVOICE_BASELINES.values(), ROW_KEY, CHECKBOX_INDEX)
EDITABLE = dict.fromkeys(IMAGE_KINDS, SCREEN_BASELINES) | {'invoice': {**INVOICE_BASELINES, BUYER: BUYER_BASELINE}}
IMAGE_REVIEW_FIELDS = {'merchant': '店铺名称', 'products': '商品名称', 'paid': '实际支付金额'}
REVIEW_FIELDS = {
    'screenshot': IMAGE_REVIEW_FIELDS,
    'invoice': {'number': '发票号码', 'items': '项目名称', 'total': '价税合计（小写）', 'buyer': BUYER},
    'nonstandard': IMAGE_REVIEW_FIELDS,
}
FILE_METRICS = (
    ('unclassified_files', '待分类文件数量'),
    ('parse_failed_screenshots', '解析失败截图数量'),
    ('parse_failed_invoices', '解析失败发票数量'),
    ('unsupported_files', '不支持格式数量'),
    ('evidence_copy_failures', '证据复制失败数量'),
)
STATES = ('需要替票', '待确认', '无需替票')
MONEY = '#,##0.00'
BLUE = '#253D59'
GRID = '#D5DEE8'
ORANGE = '#FCE8D5'
YELLOW = '#FFF2CC'
RED = '#FCE4E4'
GRAY = '#EEF0F2'
BAND = '#DCE6F1'
VML = '{urn:schemas-microsoft-com:vml}'
VML_OFFICE = '{urn:schemas-microsoft-com:office:office}'
VML_EXCEL = '{urn:schemas-microsoft-com:office:excel}'
FILE_LINK_ESCAPES = str.maketrans({char: f'%{ord(char):02x}' for char in '%# "?<>[]^\x60{}'})


def formats(book):
    def make(**options):
        return book.add_format({'font_name': '微软雅黑', 'font_size': 10,
                                'font_color': BLUE, 'valign': 'vcenter', **options})

    def detail(**options):
        return make(border=1, border_color=GRID, **options)

    def ruled(**options):
        return make(bottom=1, bottom_color=GRID, **options)

    column_formats = {
        'text': {'num_format': '@'},
        'money': {'num_format': MONEY, 'align': 'right'},
        'checkbox': {'align': 'center', 'bg_color': '#FFFFFF', 'font_color': '#FFFFFF'},
        'items': {'num_format': '@', 'text_wrap': True, 'valign': 'top'},
        'bytes': {'num_format': '#,##0', 'align': 'right'},
    }
    return {
        **{kind: make(**options) for kind, options in column_formats.items()},
        **{f'detail_{kind}': detail(**options) for kind, options in column_formats.items()},
        'url': detail(font_color='#0563C1', underline=1),
        'detail_issue': detail(font_color='#9A3426', bg_color=RED),
        # Conditional formats supply colors while the base cell format supplies the borders.
        'issue': make(font_color='#9A3426', bg_color=RED),
        'edit': book.add_format({'bg_color': YELLOW}),
        'duplicate': book.add_format({'bg_color': ORANGE}),
        'conflict': book.add_format({'bg_color': RED}),
        'excluded': book.add_format({'bg_color': GRAY}),
        'excluded_text': book.add_format({'bg_color': GRAY, 'font_color': '#546577'}),
        'group_inclusion': book.add_format({'font_color': BLUE}),
        **{f'checkbox_{name}': book.add_format({'bg_color': color, 'font_color': color})
           for name, color in [('edit', YELLOW), ('excluded', GRAY), ('band', BAND)]},
        'review': make(bg_color='#FFF1CC'),
        'substitution_needed': book.add_format({'bg_color': '#FCE4D6'}),
        'substitution_pending': book.add_format({'bg_color': '#DDEBF7'}),
        'substitution_unneeded': book.add_format({'bg_color': '#E2F0D9'}),
        'header': ruled(bg_color=BLUE, font_color='#FFFFFF', bold=True,
                        right=1, right_color='#627D98'),
        'section': make(bg_color='#E8EEF5', bold=True, align='center_across'),
        'subsection': make(bg_color='#F4F7FA', bold=True, align='center_across'),
        'title': make(bg_color=BLUE, font_color='#FFFFFF', bold=True, font_size=18, align='center_across'),
        **{f'{name}_{kind}': ruled(bg_color=fill, **options)
           for name, fill in [('metric', '#FFFFFF'), ('excluded', GRAY)]
           for kind, options in [
               ('label', {'align': 'left', 'indent': 1, 'num_format': '@'}),
               ('count', {'align': 'right', 'num_format': '#,##0'}),
               ('money', {'align': 'right', 'num_format': MONEY, 'shrink': True}),
           ]},
        'excluded_section': make(bg_color=GRAY, bold=True, align='center_across'),
        'subtitle': make(font_color='#546D86', align='center_across'),
        'metadata': make(bg_color='#F4F7FA', align='center', text_wrap=True),
        **{f'card_{name}_{part}': make(bg_color=fill, font_color=ink, bold=True, **options)
           for name, fill, ink, size in [
               ('total', BLUE, '#FFFFFF', 24),
               ('gap', '#FCE4D6', '#8E3C25', 22),
               ('orders', '#E8EEF5', BLUE, 18),
               ('invoices', '#F4F7FA', BLUE, 18),
           ]
           for part, options in [
               ('label', {'align': 'center_across'}),
               ('value', {'align': 'center', 'font_size': size, 'num_format': MONEY, 'shrink': True}),
           ]},
        'hint': make(text_wrap=True, bg_color=YELLOW),
    }


def number(value):
    return None if value is None else float(value)


def file_flags(entry):
    kind = entry.get('kind')
    return (kind == 'unclassified', kind in IMAGE_KINDS and entry.get('parse_failed', False),
            kind == 'invoice' and entry.get('parse_failed', False),
            entry.get('unsupported', entry.get('issue') == '不支持的文件类型'),
            entry.get('copy_failed', any(issue.startswith('证据复制失败:') for issue in entry['issues'])))


def file_counts(files):
    counts = Counter()
    for entry in files:
        counts.update(key for (key, _), flag in zip(FILE_METRICS, file_flags(entry)) if flag)
    return {key: counts[key] for key, _ in FILE_METRICS}


def screenshot_id(entry, index):
    source_id = entry['id'].replace('SRC-', 'IMG-')
    return f"{source_id}-{index if entry['orders'] else 0:02}"


def record_id(entry, index):
    if identities := entry.get('identities'):
        return identities[index - 1][0]
    if entry['kind'] == 'nonstandard':
        return f"NSR-{entry['first_record'] + index - 1:03}"
    return screenshot_id(entry, index) if entry['kind'] == 'screenshot' else invoice_id(entry)


def is_business_layout(result):
    version = result.get('layout_version', 1)
    # Both branches wrote version 8. Only the four-sheet generator saved evidence_dir.
    return version >= BUSINESS_LAYOUT or (version == REVIEW_V1_2_LAYOUT and 'evidence_dir' not in result)


def has_review_columns(layout_version, business_layout):
    return layout_version >= (BUSINESS_REVIEW_LAYOUT if business_layout else REVIEW_LAYOUT)


def review_states(layout_version):
    return REVIEW_STATES_V1_1 if layout_version == REVIEW_LAYOUT else REVIEW_STATES


def manual_headers(headers, visible, baselines, layout_version, business_layout):
    width = len(visible)
    review = (REVIEW,) if has_review_columns(layout_version, business_layout) else ()
    if business_layout:
        record_fields = (BATCH_NUMBER, DUPLICATE_ISSUE) if layout_version >= RECORD_LAYOUT else ()
        hidden = (RECORD_GROUP,) if record_fields else ()
        if layout_version >= BUYER_LAYOUT:
            hidden += (INCLUSION_VALUE,)
        return (*visible, *review, *record_fields, *headers[width:], *hidden)
    return (*[header for header in visible if header != BUSINESS_TYPE], *review,
            *[header for header in headers[width:] if header != baselines[BUSINESS_TYPE]])


def screenshot_headers(layout_version, business_layout=False):
    if layout_version >= MANUAL_LAYOUT:
        return manual_headers(SCREEN_HEADERS, SCREEN_VISIBLE, SCREEN_BASELINES, layout_version, business_layout)
    if layout_version >= 4:
        return SCREEN_ORDER_NAMES + SCREEN
    return SCREEN[:12] + SCREEN_ORDER_NAMES + SCREEN[12:] if layout_version >= 3 else SCREEN


def screenshot_order_names(order):
    order = order or {}
    products = '\n'.join(order.get('products') or ())
    return order.get('merchant'), products[:32767] or None


def invoice_id(entry):
    return entry['id'].replace('SRC-', 'INV-')


def invoice_headers(layout_version, business_layout=False):
    if layout_version >= MANUAL_LAYOUT:
        headers = manual_headers(INVOICE_HEADERS, INVOICE_VISIBLE, INVOICE_BASELINES, layout_version, business_layout)
        if layout_version >= BUYER_LAYOUT and business_layout:
            end = headers.index(DUPLICATE_ISSUE) + 1
            return (*headers[:end], BUYER, *headers[end:], BUYER_BASELINE)
        return headers
    if layout_version < INVOICE_SUMMARY_LAYOUT:
        return INVOICE
    return (*INVOICE[:5], INVOICE_CHECKBOX, *INVOICE[5:8], '统计计入', *INVOICE[8:12],
            '归档时重复组', '发票号码键', INVOICE_BASELINE, INVOICE_SOURCE, '统计顺序')


def source_key(entry):
    if fingerprint := entry.get('original_sha256'):
        scope = f'{entry["id"]}:' if entry.get('incremental_batch') else ''
        return sha256(f'{scope}{fingerprint}:{entry["path"]}'.encode('utf-8')).hexdigest()
    return None


def detail_records(entry):
    """Use a unique order boundary when available and the card position otherwise."""
    key = source_key(entry)
    identities = entry.get('identities')
    if entry['kind'] == 'invoice':
        yield 1, None, identities[0][1] if identities else key
        return
    orders = entry['orders'] or [None]
    boundaries = Counter(order['boundary'] for order in orders if order and order.get('boundary'))
    for index, order in enumerate(orders, 1):
        boundary = order.get('boundary') if order else None
        if boundary and boundaries[boundary] == 1:
            suffix = f'boundary:{boundary}'
        else:
            suffix = f'{"order" if order else "pending"}:{len(orders)}:{index}'
        row_key = identities[index - 1][1] if identities else f'{key}:{suffix}' if key else None
        yield index, order, row_key


def repeat_label(entry, groups):
    if group := groups.get(entry.get('group')):
        label = '重复冲突' if group['conflict_reasons'] else '重复组'
        return f'{label} {group["id"]}'
    if entry['kind'] == 'invoice':
        edits = entry.get('edits', {}).get('1', {}).get('values', {})
        if not edits.get('发票号码', entry['number']):
            return '待判断'
    if entry['kind'] in IMAGE_KINDS and not entry.get('sha256'):
        return '待判断'
    return '非重复'


def detail_data(entry, index, order, key, groups):
    kind = entry['kind']
    if kind in IMAGE_KINDS:
        merchant, products = screenshot_order_names(order)
        paid = number(order['amount']) if order else None
        source_id = entry['id'] if kind == 'nonstandard' else entry['id'].replace('SRC-', 'IMG-')
        data = {INCLUDE: kind == 'screenshot', '店铺名称': merchant, '商品名称': products,
                '记录编号': record_id(entry, index), '来源文件编号': source_id,
                '平台名称': entry['platform'], '订单拆分状态': '正常' if order else '待人工拆分',
                '实际支付金额': paid, '替票状态': STATES[0] if order else None}
        classification = (order or {}).get('business_type', entry.get('business_type', UNDECIDED))
        remark = (order or {}).get('remark')
    else:
        data = {INCLUDE: True, '记录编号': record_id(entry, index), '发票号码': entry['number'],
                '项目名称': '\n'.join(entry['items'] or ()) or None, '价税合计（小写）': number(entry['amount']),
                BUYER: entry.get('buyer'),
                INVOICE_CHECKBOX: '替票' in PurePosixPath(entry['path']).name}
        classification = entry.get('business_type', UNDECIDED)
        remark = None
    data.update({REPEAT: repeat_label(entry, groups), REMARK: remark, BUSINESS_TYPE: classification,
                 ROW_KEY: key, REVIEW: REVIEW_STATES[0]})
    if 'record_duplicates' in entry:
        duplicate = entry['record_duplicates'].get(str(index), {})
        group = duplicate.get('group')
        batch = entry.get('batch_number')
        issue = duplicate.get('issue')
        data.update({
            BATCH_NUMBER: f'第{batch}批' if batch else UNKNOWN_BATCH,
            RECORD_GROUP: group,
            DUPLICATE_ISSUE: issue,
            REPEAT: f'重复组 {group}' if group else '待核实' if issue else (
                '待判断' if data[REPEAT] == '待判断' else '非重复'),
        })
        data[INCLUDE] = duplicate.get('include', data[INCLUDE])
    for field, baseline in EDITABLE[kind].items():
        data[baseline] = data[field]
    edit = entry.get('edits', {}).get(str(index), {})
    data[REVIEW] = edit.get('review', REVIEW_STATES[0])
    for field, value in edit.get('values', {}).items():
        data[field] = value
        data[EDITABLE[kind][field]] = edit['baselines'][field]
    return data


def canonical_data(result):
    """Normalize the parsed Skill results once for both renderers."""
    groups = {group['id']: group for group in result['groups']}
    kinds = DETAIL_SHEETS if is_business_layout(result) else ('screenshot', 'invoice')
    records = {kind: [] for kind in kinds}
    sources = {}
    for entry in result['files']:
        kind = entry.get('kind')
        if kind not in records or entry.get('removed'):
            continue
        relative = entry.get('evidence', '')
        source = sources[entry['id']] = {
            'path': relative,
            'name': PurePosixPath(relative).name if relative else '证据不可用',
        }
        for index, order, key in detail_records(entry):
            cells = detail_data(entry, index, order, key, groups)
            # Apply the cell character limit to the shared values before rendering.
            for header in REVIEW_FIELDS[kind].values():
                for name in (header, EDITABLE[kind][header]):
                    if isinstance(cells[name], str):
                        cells[name] = cells[name][:32767]
            edit = entry.get('edits', {}).get(str(index), {})
            records[kind].append({
                'entry': entry, 'index': index, 'order': order, 'cells': cells,
                'source': source, 'unknown': edit.get('unknown', []),
            })
    return {'result': result, 'records': records, 'sources': sources}


def group_choices(canonical):
    records = {record['cells']['记录编号']: record['cells']
               for sheet in canonical['records'].values() for record in sheet}
    choices = []
    for group in canonical['result'].get('record_groups', ()):
        members = group['members']
        included = [identifier for identifier in members if records[identifier][INCLUDE]]
        selection = GROUP_HISTORY if len(included) > 1 else included[0] if included else GROUP_NONE
        choices.append((group['id'], members, selection))
    return choices


def write_group_choices(ws, choices, fs):
    if not choices:
        return
    header = GROUP_HEADER_ROW - 1
    ws.merge_range(header - 2, 0, header - 2, 17,
                   '重复记录的计入由本区统一控制。选择一个记录编号，或选择「全部不计入」。', fs['hint'])
    ws.write_row(header, 0, ['重复记录组', '计入记录'], fs['header'])
    offset = 0
    for row, (identifier, members, selection) in enumerate(choices, header + 1):
        ws.write_string(row, 0, identifier, fs['text'])
        ws.write_string(row, 1, selection, fs['text'])
        options = [GROUP_NONE, *members]
        ws.write_column(offset, 29, options)
        ws.data_validation(row, 1, row, 1, {
            'validate': 'list', 'source': f'=$AD${offset + 1}:$AD${offset + len(options)}',
            'ignore_blank': False, 'error_title': '请选择组内记录', 'error_message': '请选择一个记录编号或全部不计入。',
        })
        offset += len(options)
    ws.set_column('AD:AD', None, None, {'hidden': True})


def detail_sheet(ws, headers, widths, records, table, freeze, fs, formulas, styles, extra_columns=()):
    ws.hide_gridlines(2)
    ws.freeze_panes(1, freeze)
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.repeat_rows(0)
    ws.print_area(0, 0, max(1, len(records)), len(headers if extra_columns else widths) - 1)
    ws.set_default_row(26)
    ws.set_row(0, 28)
    extra_start = len(headers) - len(extra_columns)
    if not extra_columns or extra_start > len(widths):
        ws.set_column(len(widths), extra_start - 1, None, None, {'hidden': True})
    for index, width in enumerate(widths):
        ws.set_column(index, index, width, fs[styles.get(index, 'text')])
    for index, (_, width) in enumerate(extra_columns, extra_start):
        ws.set_column(index, index, width, fs['text'])
    columns = [{'header': label, 'header_format': fs['header'],
                'format': fs[f"detail_{styles.get(index, 'text')}"],
                **({'formula': formulas[index]} if index in formulas else {})}
               for index, label in enumerate(headers)]
    ws.add_table(0, 0, max(1, len(records)), len(headers) - 1,
                 {'name': table, 'style': 'Table Style Medium 2', 'columns': columns})


def write_row(ws, row, data, formulas, caches, styles, fs):
    for index, value in enumerate(data):
        cell_format = fs[f"detail_{styles.get(index, 'text')}"]
        if index in formulas:
            # Table metadata expands this shorthand automatically. The cell formula
            # written here with a cached value needs the same OOXML reference syntax.
            formula = formulas[index].replace('[@[', '[[#This Row],[')
            ws.write_formula(row, index, formula, cell_format, caches[index])
        elif isinstance(value, str):
            ws.write_string(row, index, value, cell_format)
        else:
            # The format also writes a blank cell when no value is available.
            ws.write(row, index, value, cell_format)


def evidence_link_target(evidence):
    # Excel's relative file links retain Unicode and escape reserved ASCII characters.
    return PurePosixPath(evidence).as_posix().translate(FILE_LINK_ESCAPES)


def link(ws, row, col, evidence, fs):
    if evidence:
        relative = PurePosixPath(evidence)
        url = 'external:' + evidence_link_target(evidence)
        ws.write_url(row, col, url, fs['url'], relative.name)
    else:
        ws.write_string(row, col, '证据不可用', fs['detail_issue'])


def note(ws, row, col, messages, author=None):
    if messages:
        ws.write_comment(row, col, '\n'.join(messages)[:32767], {'author': author or '发票整理'})


def source_notes(entry):
    if entry.get('parse_failed'):
        failures = [issue for issue in entry['issues'] if issue.startswith('解析失败:')]
        other = [issue for issue in entry['issues'] if not issue.startswith('解析失败:')]
        return [f"来源文件编号 {entry['id']}", *failures, *other]
    return entry['issues']


def detail_formulas(kind):
    if kind == 'invoice':
        return {'解析状态': '=IF([@[记录编号]]="","",IF(OR([@[发票号码]]="",[@[项目名称]]="",'
                'NOT(ISNUMBER([@[价税合计（小写）]]))),"待人工核实","正常"))'}
    table = IMAGE_TABLES[kind]
    return {
        '金额识别状态': '=IF([@[记录编号]]="","",IF([@[订单拆分状态]]="待人工拆分","不适用",'
            'IF(NOT(ISNUMBER([@[实际支付金额]])),"待人工核实",'
            'IF(NOT(ISNUMBER([@[初始金额]])),"人工已补齐",'
            'IF([@[实际支付金额]]=[@[初始金额]],"识别正常","人工已修正")))))',
        '拆分来源计数': '=IF(OR([@[来源文件编号]]="",[@[订单拆分状态]]<>"待人工拆分"),0,'
            f'1/COUNTIFS({table}[来源文件编号],[@[来源文件编号]],'
            f'{table}[订单拆分状态],"待人工拆分"))',
        '待识别来源计数': '=IF(OR([@[来源文件编号]]="",[@[平台名称]]<>"待识别平台"),0,'
            f'1/COUNTIFS({table}[来源文件编号],[@[来源文件编号]],'
            f'{table}[平台名称],"待识别平台"))',
    }


def detail_conditions(ws, kind, cols, boxes, width, end, fs, layout_version, native_group_checks=False):
    def ref(name):
        return f'${xl_col_to_name(cols[name])}2'

    def condition(first, last, formula, style, stop=False):
        ws.conditional_format(1, first, end, last, {
            'type': 'formula', 'criteria': formula, 'format': fs[style], 'stop_if_true': stop,
        })

    record = ref('记录编号')
    included = ref(INCLUSION_VALUE if INCLUSION_VALUE in cols else INCLUDE)
    if RECORD_GROUP in cols:
        if not native_group_checks:
            grouped = f'{ref(RECORD_GROUP)}<>""'
            condition(cols[INCLUDE], cols[INCLUDE], f'=AND({grouped},{included}=FALSE)', 'excluded_text', True)
            condition(cols[INCLUDE], cols[INCLUDE], f'={grouped}', 'group_inclusion', True)
        condition(cols[DUPLICATE_ISSUE], cols[DUPLICATE_ISSUE], f'={ref(DUPLICATE_ISSUE)}<>""', 'issue', True)
    for field, baseline in EDITABLE[kind].items():
        if field not in cols:
            continue
        value, original = ref(field), ref(baseline)
        if field in ('实际支付金额', '价税合计（小写）'):
            changed = f'OR(ISNUMBER({value})<>ISNUMBER({original}),{value}<>{original})'
        else:
            changed = f'NOT(EXACT({value},{original}))'
        style = 'checkbox_edit' if field in boxes else 'edit'
        condition(cols[field], cols[field], f'=AND({record}<>"",{changed})', style, True)

    duplicate = cols[REPEAT]
    for prefix, length, style in [('重复冲突 ', 5, 'conflict'), ('重复组 ', 4, 'duplicate')]:
        condition(duplicate, duplicate, f'=LEFT({ref(REPEAT)},{length})="{prefix}"', style, True)
    if kind in IMAGE_KINDS:
        substitution = cols['替票状态']
        for state, style in zip(STATES, ('substitution_needed', 'substitution_pending', 'substitution_unneeded')):
            condition(substitution, substitution, f'={ref("替票状态")}="{state}"', style, True)
    excluded = f'=AND({record}<>"",{included}=FALSE)'
    for name in boxes:
        col = cols[name]
        condition(col, col, excluded, 'checkbox_excluded', True)
    evidence = cols['源文件']
    condition(0, evidence - 1, excluded, 'excluded_text', True)
    if evidence + 1 < width:
        condition(evidence + 1, width - 1, excluded, 'excluded_text', True)
    # Keep the evidence link blue and underlined in an excluded row.
    condition(evidence, evidence, excluded, 'excluded', True)
    for name in boxes:
        col = cols[name]
        condition(col, col, f'=AND({record}<>"",MOD(ROW(),2)=0)', 'checkbox_band')
    review_field = '解析状态' if kind == 'invoice' else '金额识别状态'
    condition(cols[review_field], cols[review_field], f'={ref(review_field)}="待人工核实"', 'review')
    if kind in IMAGE_KINDS:
        split, substitution = cols['订单拆分状态'], cols['替票状态']
        condition(split, split, f'={ref("订单拆分状态")}="待人工拆分"', 'issue')
        ws.data_validation(1, substitution, end, substitution, {
            'validate': 'list', 'source': list(STATES), 'ignore_blank': True,
            'error_title': '请选择一个替票状态', 'error_message': '请使用下拉列表中的选项，或留空。',
        })
    for field, choices in ((BUSINESS_TYPE, BUSINESS_TYPES), (REVIEW, review_states(layout_version))):
        if field in cols:
            ws.data_validation(1, cols[field], end, cols[field], {
                'validate': 'list', 'source': list(choices), 'ignore_blank': False,
                'error_title': f'请选择{field}', 'error_message': '请使用下拉列表中的选项。',
            })


def detail_notes(ws, row, entry, index, order, data, cols):
    edit = entry.get('edits', {}).get(str(index), {})
    saved = edit.get('notes', {})
    notes = {name: [comment['text']] for name, comment in saved.items() if name in cols}
    for name in edit.get('values', {}):
        if name in cols and name not in notes and data[name] != edit['baselines'][name]:
            notes[name] = [f'已保留用户对「{name}」的修改。']
    if order and order['amount'] is None and order['reason'] and (not edit.get('preserve_notes')
            or '实际支付金额' not in saved):
        existing = notes.setdefault('实际支付金额', [])
        if order['reason'] not in existing:
            existing.append(order['reason'])
    issue_field = REPEAT if data[REPEAT].startswith('重复冲突 ') else '源文件'
    if (messages := source_notes(entry)) and (not edit.get('preserve_notes') or issue_field not in saved):
        existing = notes.setdefault(issue_field, [])
        if '\n'.join(messages) not in '\n'.join(existing):
            existing.extend(messages)
    for name, messages in notes.items():
        note(ws, row, cols[name], list(dict.fromkeys(messages)), saved.get(name, {}).get('author'))


def checkbox_fields(kind):
    return (INCLUDE, INVOICE_CHECKBOX) if kind == 'invoice' else (INCLUDE,)


def checkbox_value_column(field):
    return f'{field}控件值'


def business_sheet(ws, records, fs, kind, layout_version, business_layout, choices, extra_columns=(), *,
                   native_group_checks=False):
    if kind in IMAGE_KINDS:
        headers, table = screenshot_headers(layout_version, business_layout), IMAGE_TABLES[kind]
        widths = ((12, 28, 44, 18, 17, 16, 16, 18, 17, 18, 15, 22, 33, 34) if business_layout
                  else (12, 28, 44, 17, 16, 16, 18, 17, 18, 15, 22, 33, 34, 36))
        styles = {name: 'items' for name in (*SCREEN_ORDER_NAMES, REMARK)}
        styles['实际支付金额'] = 'money'
        wrap = (*SCREEN_ORDER_NAMES, REMARK)
    else:
        headers, table = invoice_headers(layout_version, business_layout), 'InvoiceRows'
        widths = ((12, 17, 26, 45, 18, 22, 17, 15, 22, 36, 42) if business_layout
                  else (12, 17, 26, 45, 22, 17, 15, 22, 36, 42, 36))
        styles = {'项目名称': 'items', '价税合计（小写）': 'money', REMARK: 'items'}
        wrap = ('项目名称', REMARK)
    if business_layout and REVIEW in headers:
        widths += (36,)
    if layout_version >= RECORD_LAYOUT:
        widths += (18, 34)
    if BUYER in headers:
        widths += (32,)
        styles[BUYER] = 'items'
        wrap += (BUYER,)
    if native_group_checks and INCLUSION_VALUE not in headers:
        headers += (INCLUSION_VALUE,)
    headers += tuple(name for name, _ in extra_columns)
    boxes = checkbox_fields(kind)
    styles.update(dict.fromkeys(boxes, 'checkbox'))
    cols = {name: index for index, name in enumerate(headers)}
    formulas = {cols[name]: formula for name, formula in detail_formulas(kind).items()}
    styles = {cols[name]: style for name, style in styles.items()}
    # These links stay stationary when WPS sorts the table and moves the shapes.
    storage = {field: len(headers) + 1 + index for index, field in enumerate(boxes)}
    choice_rows = {group: row for row, (group, _, _) in enumerate(choices, GROUP_HEADER_ROW + 1)} if native_group_checks else {}
    for field, col in storage.items():
        column = xl_col_to_name(col)
        raw = f'INDEX(${column}$2:${column}${max(2, len(records) + 1)},[@[{CHECKBOX_INDEX}]])'
        if field == INCLUDE and choices:
            first, last = GROUP_HEADER_ROW + 1, GROUP_HEADER_ROW + len(choices)
            selection = f'VLOOKUP([@[{RECORD_GROUP}]],\'统计总览\'!$A${first}:$B${last},2,FALSE)'
            raw = f'IF([@[{RECORD_GROUP}]]="",{raw},IF({selection}="{GROUP_HISTORY}",{raw},{selection}=[@[记录编号]]))'
        if field == INCLUDE and INCLUSION_VALUE in cols:
            formulas[cols[INCLUSION_VALUE]] = f'=IF([@[记录编号]]="","",{raw})'
            included = f'[@[{INCLUSION_VALUE}]]'
            raw = included if native_group_checks else (
                f'IF([@[{RECORD_GROUP}]]="",{included},IF({included},"{GROUP_CHECK_ON}","{GROUP_CHECK_OFF}"))')
        formulas[cols[field]] = f'=IF([@[记录编号]]="","",{raw})'
        ws.write_string(0, col, checkbox_value_column(field))
    ws.set_column(len(headers), max(storage.values()), None, None, {'hidden': True})
    detail_sheet(ws, headers, widths, records, table, 1, fs, formulas, styles, extra_columns)
    detail_conditions(ws, kind, cols, boxes, len(widths), max(1, min(len(records) + 1000, 1048575)), fs,
                      layout_version, native_group_checks)

    if kind in IMAGE_KINDS:
        splits = Counter(record['entry']['id'] for record in records if not record['order'])
        unknown = Counter(record['entry']['id'] for record in records if record['cells']['平台名称'] == '待识别平台')

    review_columns = {field: header for field, header in {**REVIEW_FIELDS[kind], 'status': REVIEW, 'id': '记录编号'}.items()
                      if header in cols} if REVIEW in cols else {}
    for row, record in enumerate(records, 1):
        entry, index, order, data = (record[name] for name in ('entry', 'index', 'order', 'cells'))
        if review_columns:
            record['excel'] = {
                'sheet': ws.name, 'row': row + 1,
                'cells': {field: xl_rowcol_to_cell(row, cols[header]) for field, header in review_columns.items()},
            }
        if kind in IMAGE_KINDS:
            value = data['实际支付金额']
            initial = data['初始金额']
            status = ('不适用' if not order else '待人工核实' if not isinstance(value, (float, int)) else
                      '人工已补齐' if not isinstance(initial, (float, int)) else
                      '识别正常' if value == initial else '人工已修正')
            cache = {'金额识别状态': status, '拆分来源计数': 0 if order else 1 / splits[entry['id']],
                     '待识别来源计数': 1 / unknown[entry['id']] if data['平台名称'] == '待识别平台' else 0}
        else:
            status = ('正常' if data['发票号码'] and data['项目名称']
                      and isinstance(data['价税合计（小写）'], (float, int)) else '待人工核实')
            cache = {'解析状态': status}
        data.update(cache)
        data[CHECKBOX_INDEX] = row
        cache.update({name: data[name] for name in boxes})
        if INCLUSION_VALUE in cols:
            cache[INCLUSION_VALUE] = data[INCLUDE]
            if data.get(RECORD_GROUP) and not native_group_checks:
                cache[INCLUDE] = GROUP_CHECK_ON if data[INCLUDE] else GROUP_CHECK_OFF
        write_row(ws, row, [data.get(name) for name in headers], formulas,
                  {cols[name]: value for name, value in cache.items()}, styles, fs)
        height = 26
        for name in wrap:
            if value := data[name]:
                chars = int(widths[cols[name]] // 2)
                lines = sum(max(1, (len(line) + chars - 1) // chars) for line in value.split('\n'))
                height = max(height, 17 * lines + 4)
        height = min(390, height)
        ws.set_row(row, height)
        for name in boxes:
            col = cols[name]
            group = data.get(RECORD_GROUP) if name == INCLUDE else None
            if group and native_group_checks:
                # Bind the read-only control to a stationary formula so it still tracks its record after sorting.
                formula = f'=\'统计总览\'!$B${choice_rows[group]}="{data["记录编号"]}"'
                ws.write_formula(row, storage[name], formula, None, data[name])
            else:
                ws.write_boolean(row, storage[name], data[name])
            if group and not native_group_checks:
                continue
            address = xl_rowcol_to_cell(row, storage[name], row_abs=True, col_abs=True)
            # XlsxWriter creates and positions the VML shape. Its checkbox variant is set after close.
            disabled = ':disabled' if group else ''
            ws.insert_button(row, col, {'caption': ' ', 'description': f'{address}:{int(data[name])}{disabled}',
                                         'width': 20, 'height': 17, 'x_offset': round(widths[col] * 3.5 - 7),
                                         'y_offset': 8})
        link(ws, row, cols['源文件'], record['source']['path'], fs)
        detail_notes(ws, row, entry, index, order, data, cols)
    if not records:
        write_row(ws, 1, [None] * len(headers), formulas,
                  {col: 0 if headers[col].endswith('来源计数') else '' for col in formulas}, styles, fs)
    return [record['cells'] for record in records]


def unclassified_sheet(ws, files, fs):
    styles = {3: 'bytes', 5: 'items'}
    detail_sheet(ws, UNCLASSIFIED, (17, 32, 12, 15, 17, 46, 40),
                 files, 'UnclassifiedFiles', 0, fs, {}, styles)
    for row, entry in enumerate(files, 1):
        reason = '\n'.join(entry['issues'])
        edit = entry.get('file_edits', {})
        values = edit.get('values', {})
        name = Path(entry['path']).name
        data = (entry['id'], name, entry['ext'][1:].upper() if entry['ext'] in ('.pdf', '.ofd') else '图片', entry.get('size'),
                values.get('分类状态', '待人工分类'), values.get('异常原因', reason[:32767]), None)
        write_row(ws, row, data, {}, {}, styles, fs)
        lines = sum(max(1, (len(line) + 22) // 23) for line in reason.splitlines())
        ws.set_row(row, min(390, max(26, 17 * lines + 4)))
        link(ws, row, 6, entry.get('evidence'), fs)
        for field, comment in edit.get('notes', {}).items():
            note(ws, row, UNCLASSIFIED.index(field), [comment['text']], comment['author'])
    if not files:
        write_row(ws, 1, [None] * len(UNCLASSIFIED), {}, {}, styles, fs)


SUMMARY_FILE_ROW = 50
SUMMARY_TOTAL_ROW = 57
DASHBOARD_TOTAL_FORMULA = '=H19+R18'
DASHBOARD_GAP_FORMULA = '=MAX(0,H18-R16)'
DASHBOARD_FILE_POSITIONS = (((12, 17), 30), ((0, 5), 34), ((0, 5), 35), ((12, 17), 32), ((12, 17), 33))


def dashboard_file_label(key, label, modern):
    return '解析失败图片数量' if modern and key == 'parse_failed_screenshots' else label


def verify_dashboard(formulas, rows, files, modern=False):
    cards = [
        ('A', '全部金额', DASHBOARD_TOTAL_FORMULA),
        ('F', '待补替票金额', DASHBOARD_GAP_FORMULA),
        ('I', '图片无需替票金额', '=H19'),
        ('N', '标准发票总金额', '=R18'),
    ]
    for col, label, formula in cards:
        if rows.get('9', {}).get(col) != label or formulas.get(col + '10') != formula[1:]:
            raise ValueError(f'总览公式或指标缺失: {label}')
    required = {f'{col}{row}' for col, start, stop in [
        ('H', 13, 20), ('R', 13, 20), ('H', 23, 25), ('R', 23, 25),
        ('F', 28, 36), ('L', 28, 34), ('R', 28, 34),
    ] for row in range(start, stop)}
    if not (required | {'A37'}) <= formulas.keys():
        raise ValueError('总览统计公式缺失')
    if modern:
        image_stats = ('H13', 'H14', 'H15', 'H16', 'H17', 'H18', 'H19', 'H23', 'H24',
                       'F28', 'F29', 'F30', 'F31', 'L33', 'R28')
        if any(table + '[' not in formulas[cell] for cell in image_stats for table in IMAGE_TABLES.values()):
            raise ValueError('总览遗漏图片明细表的统计公式')
    counts = file_counts(files)
    for (key, label), ((first, last), row) in zip(FILE_METRICS, DASHBOARD_FILE_POSITIONS):
        label = dashboard_file_label(key, label, modern)
        cells = rows.get(str(row), {})
        if cells.get(xl_col_to_name(first)) != label or cells.get(xl_col_to_name(last)) != str(counts[key]):
            raise ValueError(f'总览统计与文件结果不符: {label}')


def summary_sheet(ws, result, orders, invoices, fs, *, native_group_checks=False):
    modern = is_business_layout(result)
    included = INCLUSION_VALUE if native_group_checks or result['layout_version'] >= BUYER_LAYOUT else INCLUDE

    def image_formula(expression):
        if modern:
            return '=' + '+'.join(expression.replace(IMAGE_TABLES['screenshot'], table)
                                  for table in IMAGE_TABLES.values())
        return '=' + expression

    ws.hide_gridlines(2)
    # Wider numeric columns serve the two- and three-panel rows.
    for col, width in enumerate((38, 38, 38, 38, 44, 96, 36, 96, 16, 16, 32, 96,
                                 38, 38, 38, 38, 44, 96)):
        ws.set_column_pixels(col, col, width)
    ws.set_column('S:AB' if result.get('managed') else 'S:AA', 12, None, {'hidden': True})
    ws.set_default_row(19)
    for row, height in [(1, 8), (2, 34), (4, 8), (6, 31), (7, 10), (10, 36), (11, 11),
                        (20, 11), (25, 11), (36, 9)]:
        ws.set_row(row - 1, height)

    full = (0, 17)
    screen_panel, invoice_panel = (0, 7), (10, 17)
    parse_panel, repeat_panel, file_panel = (0, 5), (6, 11), (12, 17)

    def band(row, columns, label, style='section'):
        first, last = columns
        cell_format = fs[style]
        ws.write_string(row - 1, first, label, cell_format)
        for col in range(first + 1, last + 1):
            ws.write_blank(row - 1, col, None, cell_format)

    band(2, full, '发票整理总览', 'title')
    band(3, full, 'INVOICE MANAGEMENT', 'subtitle')
    groups = result.get('record_groups', result['groups'])
    conflicts = sum(bool(group['conflict_reasons']) for group in groups)
    detection = f'{len(groups)} 组 · {conflicts} 组冲突待核实' if groups else '无重复'
    for columns, name, value in [
        (parse_panel, '整理时间', datetime.now().strftime('%Y-%m-%d %H:%M:%S')),
        (repeat_panel, '输入文件夹', Path(result['input']).name or result['input']),
        (file_panel, '重复检测结果', detection),
    ]:
        band(5, columns, name)
        ws.merge_range(5, columns[0], 5, columns[1], value, fs['metadata'])

    def metric(row, columns, label, formula, value, money=False, excluded=False):
        first, last = columns
        style = 'excluded' if excluded else 'metric'
        label_format = fs[f'{style}_label']
        number_format = fs[f'{style}_money' if money else f'{style}_count']
        ws.write_string(row - 1, first, label, label_format)
        for col in range(first + 1, last):
            ws.write_blank(row - 1, col, None, label_format)
        ws.write_formula(row - 1, last, formula, number_format, value)

    def total(rows, field):
        return float(sum(Decimal(str(record[field])) for record in rows
                         if isinstance(record[field], (int, float))))

    screenshot_amount = '实际支付金额'
    invoice_amount = '价税合计（小写）'
    screen_valid = f'ScreenshotRows[{included}],TRUE,ScreenshotRows[订单拆分状态],"正常"'
    invoice_valid = f'InvoiceRows[{included}],TRUE,InvoiceRows[记录编号],"<>"'
    screen_status = 'ScreenshotRows[替票状态]'
    screen_paid = f'ScreenshotRows[{screenshot_amount}]'
    invoice_paid = f'InvoiceRows[{invoice_amount}]'
    selected_orders = [record for record in orders if record[INCLUDE] and record['订单拆分状态'] == '正常']
    selected_invoices = [record for record in invoices if record[INCLUDE]]
    needs = [record for record in selected_orders if record['替票状态'] == STATES[0]]
    no_need = [record for record in selected_orders if record['替票状态'] == STATES[2]]

    band(12, screen_panel, '图片订单统计')
    metric(13, screen_panel, '图片订单总数', image_formula(f'COUNTIFS({screen_valid})'), len(selected_orders))
    for row, state in enumerate((*STATES, ''), 14):
        formula = image_formula(f'COUNTIFS({screen_valid},{screen_status},"{state}")')
        metric(row, screen_panel, f'{state or "未选择"}数量', formula,
               sum((record['替票状态'] or '') == state for record in selected_orders))
    need_total = total(needs, screenshot_amount)
    no_need_total = total(no_need, screenshot_amount)
    metric(18, screen_panel, '需要替票金额', image_formula(f'SUMIFS({screen_paid},{screen_valid},{screen_status},"需要替票")'),
           need_total, money=True)
    metric(19, screen_panel, '无需替票金额', image_formula(f'SUMIFS({screen_paid},{screen_valid},{screen_status},"无需替票")'),
           no_need_total, money=True)

    band(12, invoice_panel, '标准发票统计')
    metric(13, invoice_panel, '发票总数量', f'=COUNTIFS({invoice_valid})', len(selected_invoices))
    replacements = [entry for entry in selected_invoices if entry[INVOICE_CHECKBOX] is True]
    regular = [entry for entry in selected_invoices if entry[INVOICE_CHECKBOX] is False]
    replacement_total = total(replacements, invoice_amount)
    regular_total = total(regular, invoice_amount)
    invoice_total = total(selected_invoices, invoice_amount)
    for row, checked, label, entries, value in [
        (14, True, '替票发票', replacements, replacement_total),
        (15, False, '非替票发票', regular, regular_total),
    ]:
        criteria = f'{invoice_valid},InvoiceRows[{INVOICE_CHECKBOX}],{str(checked).upper()}'
        metric(row, invoice_panel, f'{label}数量', f'=COUNTIFS({criteria})', len(entries))
        metric(row + 2, invoice_panel, f'{label}金额', f'=SUMIFS({invoice_paid},{criteria})', value, money=True)
    metric(18, invoice_panel, '发票总金额', '=SUM(R16,R17)', invoice_total, money=True)
    missing_invoices = sum(not isinstance(record[invoice_amount], (int, float)) for record in selected_invoices)
    metric(19, invoice_panel, '发票金额待补齐数量',
           f'=SUMPRODUCT(--(InvoiceRows[{included}]=TRUE),--(InvoiceRows[记录编号]<>""),--(ISNUMBER({invoice_paid})=FALSE))',
           missing_invoices)

    band(8, full, '核心金额')
    amount_gap = float(max(Decimal(0), Decimal(str(need_total)) - Decimal(str(replacement_total))))
    for columns, name, formula, value, style in [
        ((0, 4), '全部金额', DASHBOARD_TOTAL_FORMULA,
         float(Decimal(str(no_need_total)) + Decimal(str(invoice_total))), 'total'),
        ((5, 7), '待补替票金额', DASHBOARD_GAP_FORMULA, amount_gap, 'gap'),
        ((8, 12), '图片无需替票金额', '=H19', no_need_total, 'orders'),
        ((13, 17), '标准发票总金额', '=R18', invoice_total, 'invoices'),
    ]:
        band(9, columns, name, f'card_{style}_label')
        first, last = columns
        cell_format = fs[f'card_{style}_value']
        ws.merge_range(9, first, 9, last, '', cell_format)
        ws.write_formula(9, first, formula, cell_format, value)

    band(21, full, '未计入数据')
    for columns, rows, table, label, field in [
        (screen_panel, orders, 'ScreenshotRows', '图片订单' if modern else '截图订单', screenshot_amount),
        (invoice_panel, invoices, 'InvoiceRows', '标准发票', invoice_amount),
    ]:
        criteria = f'{table}[{included}],FALSE,{table}[记录编号],"<>"'
        excluded = [record for record in rows if record[INCLUDE] is False]
        band(22, columns, f'未计入{label}', 'excluded_section')
        metric(23, columns, '数量', image_formula(f'COUNTIFS({criteria})') if table == 'ScreenshotRows'
               else f'=COUNTIFS({criteria})', len(excluded), excluded=True)
        expression = f'SUMIFS({table}[{field}],{criteria})'
        metric(24, columns, '金额', image_formula(expression) if table == 'ScreenshotRows' else '=' + expression,
               total(excluded, field),
               money=True, excluded=True)

    band(26, full, '数据质量与异常')
    for columns, label in [(parse_panel, '解析与识别'), (repeat_panel, '重复检测'), (file_panel, '文件处理')]:
        band(27, columns, label, 'subsection')
    review_amount = 'ScreenshotRows[金额识别状态],"待人工核实"'
    missing = sum(record['金额识别状态'] == '待人工核实' for record in orders)
    metric(28, parse_panel, '金额待核实数量', image_formula(f'COUNTIF({review_amount})'), missing)
    metric(29, parse_panel, '需要替票但金额待补齐数量',
           image_formula(f'COUNTIFS({screen_valid},{screen_status},"需要替票",{review_amount})'),
           sum(record['金额识别状态'] == '待人工核实' for record in needs))
    media = '图片' if modern else '截图'
    metric(30, parse_panel, f'{media}待人工拆分数量', image_formula('ROUND(SUM(ScreenshotRows[拆分来源计数]),0)'),
           round(sum(record['拆分来源计数'] for record in orders)))
    metric(31, parse_panel, f'平台待识别来源{media}数量', image_formula('ROUND(SUM(ScreenshotRows[待识别来源计数]),0)'),
           round(sum(record['待识别来源计数'] for record in orders)))
    invoice_issues = sum(record['解析状态'] == '待人工核实' for record in invoices)
    metric(32, parse_panel, '发票解析异常数量', '=COUNTIF(InvoiceRows[解析状态],"待人工核实")', invoice_issues)
    metric(33, parse_panel, '发票号码待核实数量', '=COUNTIFS(InvoiceRows[发票号码],"",InvoiceRows[记录编号],"<>")',
           sum(not record['发票号码'] for record in invoices))
    for row, group in enumerate(groups):
        ws.write_string(row, 18, group['kind'])
        ws.write_number(row, 19, group['record_count'])
        ws.write_number(row, 20, int(bool(group['conflict_reasons'])))
    last_group = max(1, len(groups))
    kinds, records, conflict_cells = (f'${col}$1:${col}${last_group}' for col in ('S', 'T', 'U'))
    for row, kind, label in [(28, 'screenshot', media), (30, 'invoice', '发票')]:
        matching = [group for group in groups if group['kind'] == kind]
        metric(row, repeat_panel, f'重复{label}组数', f'=COUNTIF({kinds},"{kind}")', len(matching))
        metric(row + 1, repeat_panel, f'重复{label}记录数', f'=SUMIF({kinds},"{kind}",{records})',
               sum(group['record_count'] for group in matching))
    metric(32, repeat_panel, '冲突待核实组数', f'=SUM({conflict_cells})', conflicts)
    metric(33, repeat_panel, '待判断重复记录数',
           image_formula('COUNTIF(ScreenshotRows[重复标识],"待判断")') + '+COUNTIF(InvoiceRows[重复标识],"待判断")',
           sum(record[REPEAT] == '待判断' for record in (*orders, *invoices)))
    metric(28, file_panel, f'{media}订单表内行数', image_formula('COUNTIF(ScreenshotRows[记录编号],"<>")'), len(orders))
    metric(29, file_panel, '标准发票记录数', '=COUNTIF(InvoiceRows[记录编号],"<>")', len(invoices))

    files = result['files']
    last_file = max(1, len(files))
    for row, entry in enumerate(files):
        if not entry.get('evidence'):
            ws.write_string(row, 21, entry['id'])
        for col, flag in enumerate(file_flags(entry), 22):
            ws.write_number(row, col, int(flag))
        if result.get('managed') and entry.get('sha256'):
            ws.write_string(row, 27, f'{entry["id"]}:{entry["sha256"]}')
    metric(31, file_panel, '归档或输入异常文件数', f'=COUNTA($V$1:$V${last_file})',
           sum(not entry.get('evidence') for entry in files))
    counts = file_counts(files)
    for index, ((key, label), (columns, row)) in enumerate(zip(FILE_METRICS, DASHBOARD_FILE_POSITIONS)):
        label = dashboard_file_label(key, label, modern)
        col = xl_col_to_name(22 + index)
        metric(row, columns, label, f'=SUM(${col}$1:${col}${last_file})', counts[key])

    ws.merge_range('A37:R37', '', fs['hint'])
    incomplete = f'存在未确认状态、缺失金额或待拆分{media}。请核对总览和明细。'
    ready = '总览金额随明细的勾选、状态与金额更新。'
    unresolved = sum(record['替票状态'] in (None, '待确认') for record in selected_orders)
    ws.write_formula('A37', f'=IF(OR(H15>0,H17>0,R19>0,F28>0,F30>0),"{incomplete}","{ready}")', fs['hint'],
                     incomplete if unresolved or missing_invoices or missing
                     or any(record['拆分来源计数'] for record in orders) else ready)
    ws.merge_range('A38:R38', '筛选「重复标识」查看重复记录，用「是否计入」控制汇总。普通备注写在「备注」列，修改原因可写在单元格 Notes。', fs['text'])
    ws.set_landscape()
    ws.center_horizontally()
    ws.fit_to_pages(1, 1)
    ws.print_area('A2:R38')


def write_checkbox_forms(template, path):
    """Convert the VML placeholders to linked form checkboxes accepted by WPS."""
    for prefix, namespace in [('v', VML), ('o', VML_OFFICE), ('x', VML_EXCEL)]:
        ElementTree.register_namespace(prefix, namespace[1:-1])
    with ZipFile(template) as source, ZipFile(path, 'w', ZIP_DEFLATED) as destination:
        for member in source.namelist():
            data = source.read(member)
            if member.endswith('.vml'):
                doc = ElementTree.fromstring(data)
                for shape in doc.findall(f'{VML}shape'):
                    client = shape.find(f'{VML_EXCEL}ClientData[@ObjectType="Button"]')
                    if client is None:
                        continue
                    address, checked, *disabled = shape.attrib.pop('alt').split(':')
                    for attribute in (f'{VML_OFFICE}button', 'fillcolor', 'strokecolor'):
                        del shape.attrib[attribute]
                    shape.set('filled', 'f')
                    shape.set('stroked', 'f')
                    shape.remove(shape.find(f'{VML}fill'))
                    client.set('ObjectType', 'Checkbox')
                    if disabled:
                        client.insert(list(client).index(client.find(f'{VML_EXCEL}Anchor')) + 1,
                                      ElementTree.Element(f'{VML_EXCEL}Disabled'))
                    macro = client.find(f'{VML_EXCEL}FmlaMacro')
                    index = list(client).index(macro)
                    client.remove(macro)
                    for name, value in [('Checked', checked), ('FmlaLink', address)]:
                        child = ElementTree.Element(f'{VML_EXCEL}{name}')
                        child.text = value
                        client.insert(index, child)
                        index += 1
                    client.find(f'{VML_EXCEL}PrintObject').text = 'True'
                data = ElementTree.tostring(doc, encoding='utf-8', xml_declaration=True)
            destination.writestr(member, data)


def render_workbook(canonical, temp_dir):
    result = canonical['result']
    files = result['files']
    layout_version = result['layout_version']
    business_layout = is_business_layout(result)
    choices = group_choices(canonical)
    output = BytesIO()
    with TemporaryFile(dir=temp_dir) as template:
        with xlsxwriter.Workbook(template, {'strings_to_formulas': False, 'strings_to_urls': False}) as book:
            book.set_calc_mode('auto')
            if managed := result.get('managed'):
                # Identical inputs in independent tasks must start separate browser review datasets.
                book.set_custom_property('InvoiceOrganizerRun', managed['batch'])
            fs = formats(book)
            summary, screenshot, invoice, unclassified = (book.add_worksheet(name) for name in SHEET_NAMES[:4])
            orders, invoices = (business_sheet(ws, canonical['records'][kind], fs, kind, layout_version,
                                               business_layout, choices)
                                for ws, kind in ((screenshot, 'screenshot'), (invoice, 'invoice')))
            unclassified_sheet(unclassified, [entry for entry in files if entry.get('kind') == 'unclassified'], fs)
            if business_layout:
                kind = 'nonstandard'
                sheet = book.add_worksheet(DETAIL_SHEETS[kind])
                orders.extend(business_sheet(sheet, canonical['records'][kind], fs, kind, layout_version,
                                             business_layout, choices))
            summary_sheet(summary, result, orders, invoices, fs)
            write_group_choices(summary, choices, fs)
            metadata = [(kind, record['cells']['记录编号'], ','.join(record['unknown']))
                        for kind, records in canonical['records'].items() for record in records if record['unknown']]
            if metadata:
                sheet = book.add_worksheet(REVIEW_META_SHEET)
                sheet.hide()
                sheet.write_row(0, 0, ('版本', '1'))
                sheet.write_row(1, 0, REVIEW_META_HEADERS)
                for row, values in enumerate(metadata, 2):
                    sheet.write_row(row, 0, values)
            summary.activate()
        write_checkbox_forms(template, output)
    return output.getvalue()
