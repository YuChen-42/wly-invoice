from collections import Counter
from datetime import datetime
from pathlib import Path, PurePosixPath
from xlsxwriter.utility import xl_col_to_name

import xlsxwriter


SCREEN = ('记录编号', '来源文件编号', '平台名称', '订单拆分状态', '实际支付金额',
          '金额识别状态', '替票状态', '是否重复', '重复组编号', '重复处理结果',
          '统计计入', '源文件', '初始平台', '初始金额', '拆分来源计数', '待识别来源计数')
SCREEN_ORDER_NAMES = ('店铺名称', '商品名称')
INVOICE = ('记录编号', '发票号码', '项目名称', '价税合计（小写）', '解析状态',
           '是否重复', '重复组编号', '重复处理结果', '源文件', '初始号码',
           '初始项目', '初始合计', '号码计数', '归档时重复组', '发票号码键')
UNCLASSIFIED = ('来源文件编号', '原始文件名', '文件格式', '文件大小', '分类状态', '异常原因', '源文件')
SHEET_NAMES = ('统计总览', '截图订单明细', '标准发票明细', '待分类文件')
LAYOUT_VERSION = 4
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
        'edit': make(bg_color=YELLOW),
        'duplicate': make(bg_color=ORANGE),
        'review': make(bg_color='#FFF1CC'),
        'green': make(bg_color='#DDF2E5'),
        'empty': make(bg_color='#F2F4F6'),
        'header': ruled(bg_color=BLUE, font_color='#FFFFFF', bold=True,
                        right=1, right_color='#627D98'),
        'section': make(bg_color='#EAF0F6', bold=True),
        'title': make(bg_color=BLUE, font_color='#FFFFFF', bold=True, font_size=18),
        'metric_label': ruled(num_format='@'),
        'metric': ruled(bg_color='#EAF0F6', font_size=16, bold=True, align='right',
                        num_format=MONEY, left=1, left_color=GRID),
        'count': ruled(align='right', num_format='#,##0'),
        'subtitle': make(font_color='#546D86'),
        'hint': make(text_wrap=True, bg_color=YELLOW),
    }


def number(value):
    return None if value is None else float(value)


def file_flags(entry):
    kind = entry.get('kind')
    return (kind == 'unclassified', kind == 'screenshot' and entry.get('parse_failed', False),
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


def screenshot_headers(layout_version):
    if layout_version >= 4:
        return SCREEN_ORDER_NAMES + SCREEN
    return SCREEN[:12] + SCREEN_ORDER_NAMES + SCREEN[12:] if layout_version >= 3 else SCREEN


def screenshot_order_names(order):
    order = order or {}
    products = '\n'.join(order.get('products') or ())
    return order.get('merchant'), products[:32767] or None


def invoice_id(entry):
    return entry['id'].replace('SRC-', 'INV-')


def repeat_state(entry, result):
    if not entry.get('group'):
        return '非重复'
    group = result[entry['group']]
    if group['conflict_reasons']:
        return '冲突待核实'
    if group.get('removed_evidence'):
        return '保留代表（已去重）'
    return '全部保留' if 'removed_evidence' in group else '重复组待选择'


def detail_sheet(ws, headers, widths, records, table, freeze, fs, formulas, styles):
    ws.hide_gridlines(2)
    ws.freeze_panes(1, freeze)
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.repeat_rows(0)
    ws.print_area(0, 0, max(1, len(records)), len(widths) - 1)
    ws.set_default_row(26)
    ws.set_row(0, 28)
    ws.set_column(len(widths), len(headers) - 1, None, None, {'hidden': True})
    for index, width in enumerate(widths):
        ws.set_column(index, index, width, fs[styles.get(index, 'text')])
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


def link(ws, row, col, entry, fs):
    if evidence := entry.get('evidence'):
        relative = PurePosixPath(evidence)
        url = 'external:' + evidence_link_target(evidence)
        ws.write_url(row, col, url, fs['url'], relative.name)
    else:
        ws.write_string(row, col, '证据不可用', fs['detail_issue'])


def note(ws, row, col, messages):
    if messages:
        ws.write_comment(row, col, '\n'.join(messages)[:1600], {'author': '发票整理'})


def source_notes(entry):
    if entry.get('parse_failed'):
        failures = [issue for issue in entry['issues'] if issue.startswith('解析失败:')]
        other = [issue for issue in entry['issues'] if not issue.startswith('解析失败:')]
        return [f"来源文件编号 {entry['id']}", *failures, *other]
    return entry['issues']


def screenshot_sheet(ws, files, groups, fs, layout_version):
    rows = [(entry, index, order) for entry in files
            for index, order in enumerate(entry['orders'] or [None], 1)]
    headers = screenshot_headers(layout_version)
    show_names = layout_version >= 3
    names_first = layout_version >= 4
    offset = len(SCREEN_ORDER_NAMES) if names_first else 0
    widths = (17, 16, 14, 18, 17, 18, 15, 12, 17, 22, 12, 32)
    cell_styles = {4 + offset: 'money'}
    if show_names:
        widths = (28, 44) + widths if names_first else widths + (28, 44)
        cell_styles.update({headers.index(name): 'items' for name in SCREEN_ORDER_NAMES})
    initial_platform = xl_col_to_name(len(widths))
    initial_amount = xl_col_to_name(len(widths) + 1)
    split_count = len(widths) + 2
    unidentified_count = len(widths) + 3
    amount_status = 5 + offset
    substitution = 6 + offset
    formulas = {
        amount_status: '=IF([@[记录编号]]="","",IF([@[订单拆分状态]]="待人工拆分","不适用",'
           'IF(NOT(ISNUMBER([@[实际支付金额]])),"待人工核实",'
           'IF(NOT(ISNUMBER([@[初始金额]])),"人工已补齐",'
           'IF([@[实际支付金额]]=[@[初始金额]],"识别正常","人工已修正")))))',
        split_count: '=IF(OR([@[来源文件编号]]="",[@[订单拆分状态]]<>"待人工拆分"),0,'
            '1/COUNTIFS(ScreenshotRows[来源文件编号],[@[来源文件编号]],'
            'ScreenshotRows[订单拆分状态],"待人工拆分"))',
        unidentified_count: '=IF(OR([@[来源文件编号]]="",[@[平台名称]]<>"待识别平台"),0,'
            '1/COUNTIFS(ScreenshotRows[来源文件编号],[@[来源文件编号]],'
            'ScreenshotRows[平台名称],"待识别平台"))',
    }
    detail_sheet(ws, headers, widths,
                 rows, 'ScreenshotRows', 3, fs, formulas, cell_styles)
    width = max(1, min(len(rows) + 1000, 1048575))
    ws.data_validation(1, substitution, width, substitution, {
        'validate': 'list', 'source': list(STATES), 'ignore_blank': True,
        'error_title': '请选择一个替票状态', 'error_message': '请使用下拉列表中的选项，或留空。',
    })

    def ref(index):
        return f'${xl_col_to_name(index + offset)}2'

    record = ref(0)
    paid = ref(4)
    initial_paid = f'${initial_amount}2'
    for col, condition in [
        (2, f'=AND({record}<>"",{ref(2)}<>${initial_platform}2)'),
        (4, f'=AND({record}<>"",OR(ISNUMBER({paid})<>ISNUMBER({initial_paid}),{paid}<>{initial_paid}))'),
        (6, f'=AND({record}<>"",{ref(6)}<>"")'),
    ]:
        ws.conditional_format(1, col + offset, width, col + offset, {'type': 'formula', 'criteria': condition,
                              'format': fs['edit'], 'stop_if_true': True})
    for state, color in zip((*STATES, ''), ('issue', 'review', 'green', 'empty')):
        ws.conditional_format(1, substitution, width, substitution, {
            'type': 'formula', 'criteria': f'=AND({record}<>"",{ref(6)}="{state}")', 'format': fs[color],
        })
    ws.conditional_format(1, 7 + offset, width, 10 + offset, {
        'type': 'formula', 'criteria': f'={ref(9)}="冲突待核实"', 'format': fs['issue'], 'stop_if_true': True,
    })
    ws.conditional_format(1, 7 + offset, width, 9 + offset, {
        'type': 'formula', 'criteria': f'={ref(7)}="是"', 'format': fs['duplicate'],
    })
    ws.conditional_format(1, 3 + offset, width, 3 + offset, {
        'type': 'formula', 'criteria': f'={ref(3)}="待人工拆分"', 'format': fs['issue'],
    })
    ws.conditional_format(1, amount_status, width, amount_status, {
        'type': 'formula', 'criteria': f'={ref(5)}="待人工核实"', 'format': fs['review'],
    })
    for row, (entry, index, order) in enumerate(rows, 1):
        source_id = entry['id'].replace('SRC-', 'IMG-')
        order_id = screenshot_id(entry, index)
        value = number(order['amount']) if order else None
        status = repeat_state(entry, groups)
        count = ('待核实' if status == '冲突待核实' else
                 '是' if order and entry.get('representative', True) else '否')
        platform = entry['platform']
        names = screenshot_order_names(order) if show_names else ()
        details = (order_id, source_id, platform, '正常' if order else '待人工拆分', value, None,
                   None, '是' if entry.get('group') else '否', entry.get('group'), status, count, None)
        visible = names + details if names_first else details + names
        data = (*visible, platform, value, None, None)
        caches = {
            amount_status: ('不适用' if not order else '待人工核实' if value is None else '识别正常'),
            split_count: 0 if order else 1 / (entry['orders'] or [None]).count(None),
            unidentified_count: 1 / len(entry['orders'] or [None]) if platform == '待识别平台' else 0,
        }
        write_row(ws, row, data, formulas, caches, cell_styles, fs)
        if any(names):
            height = 26
            for name, chars in zip(names, (13, 20)):
                lines = (name or '').split('\n')
                count = sum(max(1, (len(line) + chars - 1) // chars) for line in lines)
                height = max(height, 17 * count + 4)
            ws.set_row(row, min(390, height))
        link(ws, row, 11 + offset, entry, fs)
        if order and value is None and order['reason']:
            note(ws, row, 4 + offset, [order['reason']])
        note(ws, row, (9 if status == '冲突待核实' else 11) + offset, source_notes(entry))
    if not rows:
        write_row(ws, 1, [None] * len(headers), formulas,
                  {amount_status: '', split_count: 0, unidentified_count: 0}, cell_styles, fs)
    return rows


def invoice_sheet(ws, files, groups, fs):
    # A text prefix preserves leading zeros when Excel compares keys with COUNTIF.
    key = '[@[发票号码键]]'
    keys = 'InvoiceRows[发票号码键]'
    criterion = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({key},"~","~~"),"*","~*"),"?","~?")'
    duplicate = (f'OR(COUNTIF({keys},{criterion})>1,AND([@[重复处理结果]]="保留代表（已去重）",'
                 'EXACT([@[发票号码]],[@[初始号码]])))')
    formulas = {
        4: '=IF([@[记录编号]]="","",IF(OR([@[发票号码]]="",[@[项目名称]]="",'
           'NOT(ISNUMBER([@[价税合计（小写）]]))),"待人工核实","正常"))',
        5: f'=IF([@[记录编号]]="","",IF({key}="","待判断",IF({duplicate},"是","否")))',
        6: f'=IF(EXACT([@[发票号码]],[@[初始号码]]),IF([@[归档时重复组]]="","",[@[归档时重复组]]),'
           f'IF([@[是否重复]]="是","待重新核实",""))',
        12: f'=IF({key}="",0,--(MATCH({criterion},{keys},0)=ROW()-ROW(InvoiceRows[[#Headers],[发票号码键]])))',
        14: '=IF(OR([@[记录编号]]="",[@[发票号码]]=""),"","N"&[@[发票号码]])',
    }
    cell_styles = {2: 'items', 3: 'money'}
    detail_sheet(ws, INVOICE, (17, 26, 45, 22, 17, 12, 17, 22, 48),
                 files, 'InvoiceRows', 2, fs, formulas, cell_styles)
    width = max(1, min(len(files) + 1000, 1048575))
    for col, condition in [
        (1, '=AND($A2<>"",NOT(EXACT($B2,$J2)))'),
        (2, '=AND($A2<>"",NOT(EXACT($C2,$K2)))'),
        (3, '=AND($A2<>"",OR(ISNUMBER($D2)<>ISNUMBER($L2),$D2<>$L2))'),
    ]:
        ws.conditional_format(1, col, width, col, {'type': 'formula', 'criteria': condition,
                              'format': fs['edit']})
    ws.conditional_format(1, 5, width, 7, {
        'type': 'formula', 'criteria': '=$H2="冲突待核实"', 'format': fs['issue'], 'stop_if_true': True,
    })
    ws.conditional_format(1, 5, width, 7, {
        'type': 'formula', 'criteria': '=$F2="是"', 'format': fs['duplicate'],
    })
    ws.conditional_format(1, 4, width, 4, {
        'type': 'formula', 'criteria': '=$E2="待人工核实"', 'format': fs['review'],
    })
    frequencies = Counter(entry['number'] for entry in files if entry['number'] is not None)
    seen = set()
    for row, entry in enumerate(files, 1):
        identifier = invoice_id(entry)
        invoice_number = entry['number']
        items = '\n'.join(entry['items']) if entry['items'] else None
        value = number(entry['amount'])
        group = entry.get('group')
        status = repeat_state(entry, groups)
        data = (identifier, invoice_number, items, value, None, None, None, status,
                None, invoice_number, items, value, None, group, None)
        caches = {4: '正常' if None not in (invoice_number, items, value) else '待人工核实',
                  5: ('待判断' if not invoice_number else
                      '是' if frequencies[invoice_number] > 1 or status == '保留代表（已去重）' else '否'),
                  6: group or '', 12: int(invoice_number is not None and invoice_number not in seen),
                  14: f'N{invoice_number}' if invoice_number else ''}
        seen.add(invoice_number)
        write_row(ws, row, data, formulas, caches, cell_styles, fs)
        if items:
            lines = sum(max(1, (len(item) + 19) // 20) for item in entry['items'])
            ws.set_row(row, min(390, max(26, 17 * lines + 4)))
        link(ws, row, 8, entry, fs)
        note(ws, row, 7 if status == '冲突待核实' else 8, source_notes(entry))
    if not files:
        write_row(ws, 1, [None] * len(INVOICE), formulas,
                  {4: '', 5: '', 6: '', 12: 0, 14: ''}, cell_styles, fs)


def unclassified_sheet(ws, files, fs):
    styles = {3: 'bytes', 5: 'items'}
    detail_sheet(ws, UNCLASSIFIED, (17, 32, 12, 15, 17, 46, 40),
                 files, 'UnclassifiedFiles', 0, fs, {}, styles)
    for row, entry in enumerate(files, 1):
        reason = '\n'.join(entry['issues'])
        name = Path(entry['path']).name
        data = (entry['id'], name, 'PDF' if entry['ext'] == '.pdf' else '图片', entry.get('size'),
                '待人工分类', reason[:32767], None)
        write_row(ws, row, data, {}, {}, styles, fs)
        lines = sum(max(1, (len(line) + 22) // 23) for line in reason.splitlines())
        ws.set_row(row, min(390, max(26, 17 * lines + 4)))
        link(ws, row, 6, entry, fs)
    if not files:
        write_row(ws, 1, [None] * len(UNCLASSIFIED), {}, {}, styles, fs)


def summary_sheet(ws, result, screenshots, orders, invoices, fs):
    ws.hide_gridlines(2)
    ws.set_column('A:A', 4)
    ws.set_column('B:B', 46)
    ws.set_column('C:C', 24)
    ws.set_column('D:D', 4)
    ws.set_column('E:G', 12, None, {'hidden': True})
    ws.set_default_row(23)
    ws.set_row(1, 34)
    ws.merge_range('B2:C2', '发票整理总览', fs['title'])
    ws.merge_range('B3:C3', 'INVOICE MANAGEMENT · SUMMARY', fs['subtitle'])
    groups = result['groups']
    conflict_count = sum(bool(group['conflict_reasons']) for group in groups)
    screenshots_conflict = sum(bool(group['conflict_reasons']) and group['kind'] == 'screenshot'
                               for group in groups)
    decision = ('无重复' if not groups else '待选择' if result['phase'] == 'preview' else
                '已去重' if any(group['removed_evidence'] for group in groups) else '全部保留')
    if conflict_count:
        decision += ' · 存在冲突待核实'
    for row, name, value in [
        (4, '整理时间', datetime.now().strftime('%Y-%m-%d %H:%M:%S')),
        (5, '输入文件夹', Path(result['input']).name or result['input']),
        (6, '去重处理结果', decision),
    ]:
        ws.write_string(row, 1, name, fs['text'])
        ws.write_string(row, 2, value, fs['text'])

    def section(row, label):
        ws.merge_range(row - 1, 1, row - 1, 2, label, fs['section'])

    def metric(row, label, formula, value, fmt='count'):
        ws.write_string(row - 1, 1, label, fs['metric_label'])
        ws.write_formula(row - 1, 2, formula, fs[fmt], value)

    for row, group in enumerate(groups):
        ws.write_string(row, 4, group['kind'])
        ws.write_number(row, 5, group.get('removed_evidence') or group['removable_evidence'])
        ws.write_number(row, 6, int(bool(group['conflict_reasons'])))
    end = max(1, len(groups))
    kind_cells, excess_cells, conflicts = (f'${col}$1:${col}${end}' for col in ('E', 'F', 'G'))
    included = [order for entry, _, order in orders if order and entry.get('representative', True)]
    missing = sum(order['amount'] is None for order in included)
    eligible = 'ScreenshotRows[统计计入],"是"'
    states = 'ScreenshotRows[替票状态]'
    section(9, '核心指标')
    ws.set_row(9, 32)
    metric(10, '已识别的需要替票金额',
           f'=SUMIFS(ScreenshotRows[实际支付金额],{eligible},{states},"需要替票")', 0, 'metric')
    metric(11, '截图订单记录数（统计口径）', f'=COUNTIFS({eligible})', len(included))
    metric(12, '标准发票唯一号码数', '=SUM(InvoiceRows[号码计数])',
           len({entry['number'] for entry in invoices if entry['number']}))
    section(14, '替票状态分布')
    for row, state in enumerate((*STATES, ''), 15):
        metric(row, f'{state or "未选择"}数量', f'=COUNTIFS({eligible},{states},"{state}")',
               0 if state else len(included))
    section(20, '数据质量与异常')
    metric(21, '金额待核实数量', f'=COUNTIFS({eligible},ScreenshotRows[金额识别状态],"待人工核实")', missing)
    metric(22, '需要替票但金额待补齐数量',
           f'=COUNTIFS({eligible},{states},"需要替票",ScreenshotRows[金额识别状态],"待人工核实")', 0)
    metric(23, '截图待人工拆分数量', '=ROUND(SUM(ScreenshotRows[拆分来源计数]),0)',
           sum(None in (entry['orders'] or [None]) for entry in screenshots))
    metric(24, '平台待识别来源截图数量', '=ROUND(SUM(ScreenshotRows[待识别来源计数]),0)',
           sum(entry['platform'] == '待识别平台' for entry in screenshots))
    metric(25, '发票解析异常数量', '=COUNTIF(InvoiceRows[解析状态],"待人工核实")',
           sum(None in (entry['number'], entry['items'], entry['amount']) for entry in invoices))
    metric(26, '发票号码待核实数量', '=COUNTIFS(InvoiceRows[发票号码],"",InvoiceRows[记录编号],"<>")',
           sum(not entry['number'] for entry in invoices))
    for row, kind, label in [(27, 'screenshot', '截图'), (29, 'invoice', '发票')]:
        matching = [group for group in groups if group['kind'] == kind]
        metric(row, f'重复{label}组数', f'=COUNTIF({kind_cells},"{kind}")', len(matching))
        metric(row + 1, f'多余{label}文件或记录数量',
               f'=SUMIF({kind_cells},"{kind}",{excess_cells})',
               sum(group.get('removed_evidence') or group['removable_evidence'] for group in matching))
    metric(31, '冲突待核实组数', f'=SUM({conflicts})', conflict_count)
    metric(32, '因冲突排除的截图组数', f'=SUMIF({kind_cells},"screenshot",{conflicts})', screenshots_conflict)
    metric(33, '截图订单表内行数', '=COUNTIF(ScreenshotRows[记录编号],"<>")', len(orders))
    metric(34, '标准发票记录数', '=COUNTIF(InvoiceRows[记录编号],"<>")', len(invoices))
    metric(35, '归档或输入异常文件数', f'=COUNTA($H$1:$H${max(1, len(result["files"]))})',
           sum(not entry.get('evidence') for entry in result['files']))
    ws.set_column('H:H', 12, None, {'hidden': True})
    for row, entry in enumerate(result['files']):
        if not entry.get('evidence'):
            ws.write_string(row, 7, entry['id'])
    hint_row = 37
    if result.get('layout_version', LAYOUT_VERSION) >= 2:
        counts = file_counts(result['files'])
        ws.set_column(8, 8 + len(FILE_METRICS) - 1, 12, None, {'hidden': True})
        for row, entry in enumerate(result['files']):
            for col, flag in enumerate(file_flags(entry), 8):
                ws.write_number(row, col, int(flag))
        last = max(1, len(result['files']))
        for row, (key, label) in enumerate(FILE_METRICS, 36):
            column = xl_col_to_name(row - 36 + 8)
            metric(row, label, f'=SUM(${column}$1:${column}${last})', counts[key])
        hint_row += len(FILE_METRICS)
    ws.merge_range(f'B{hint_row}:C{hint_row}', '', fs['hint'])
    ws.set_row(hint_row - 1, 34)
    hint = '存在待选择、缺失金额、待拆分截图或冲突，已识别金额尚未完整。'
    ready = '替票总金额随明细的状态与金额更新。'
    ws.write_formula(f'B{hint_row}', f'=IF(OR(C18>0,C21>0,C23>0,C31>0),"{hint}","{ready}")',
                     fs['hint'], hint if included or screenshots_conflict or conflict_count
                     or any(None in (entry['orders'] or [None]) for entry in screenshots) else ready)
    ws.merge_range(f'B{hint_row + 1}:C{hint_row + 1}', '人工修正后，用单元格“新建备注”补充说明。', fs['subtitle'])
    ws.set_portrait()
    ws.fit_to_pages(1, 1)
    ws.print_area(f'B2:C{hint_row + 1}')


def write_workbook(path, result):
    layout_version = result.get('layout_version', LAYOUT_VERSION)
    files = [entry for entry in result['files'] if not entry.get('removed')]
    screenshots = [entry for entry in files if entry.get('kind') == 'screenshot']
    invoices = [entry for entry in files if entry.get('kind') == 'invoice']
    unclassified = [entry for entry in files if entry.get('kind') == 'unclassified']
    groups = {group['id']: group for group in result['groups']}
    with xlsxwriter.Workbook(path, {'strings_to_formulas': False, 'strings_to_urls': False}) as book:
        book.set_calc_mode('auto')
        fs = formats(book)
        summary, screenshots_sheet, invoices_sheet = (book.add_worksheet(name) for name in SHEET_NAMES[:3])
        orders = screenshot_sheet(screenshots_sheet, screenshots, groups, fs, layout_version)
        invoice_sheet(invoices_sheet, invoices, groups, fs)
        if layout_version >= 2:
            unclassified_sheet(book.add_worksheet(SHEET_NAMES[3]), unclassified, fs)
        summary_sheet(summary, result, screenshots, orders, invoices, fs)
        summary.activate()
