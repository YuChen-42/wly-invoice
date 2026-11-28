"""Read and validate saved workbooks and preserve historical cell formatting."""

from copy import deepcopy
from io import BytesIO
from pathlib import PurePosixPath
import re
from urllib.parse import unquote
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree as XML
from xlsxwriter.utility import xl_col_to_name

from invoice import MAIN_NS as S, REL_ID, review_metadata, safe_evidence, shared_strings, workbook_rows
from workbook import (
    BATCH_NUMBER, BUSINESS_REVIEW_LAYOUT, BUYER_LAYOUT, CHECKBOX_INDEX, DETAIL_SHEETS, FILE_METRICS,
    EDITABLE, IMAGE_TABLES, INCLUDE, INCLUSION_VALUE, RECORD_GROUP, RECORD_LAYOUT, REVIEW, REVIEW_STATES, SHEET_NAMES,
    UNCLASSIFIED, VML_EXCEL,
    checkbox_fields, checkbox_value_column, invoice_headers, screenshot_headers,
)


SHEET_KINDS = ('summary', 'screenshot', 'invoice', 'unclassified', 'nonstandard')
HEADERS = {'screenshot': screenshot_headers(BUSINESS_REVIEW_LAYOUT, True),
           'nonstandard': screenshot_headers(BUSINESS_REVIEW_LAYOUT, True),
           'invoice': invoice_headers(BUSINESS_REVIEW_LAYOUT, True), 'unclassified': UNCLASSIFIED}
TABLES = {**IMAGE_TABLES, 'invoice': 'InvoiceRows', 'unclassified': 'UnclassifiedFiles'}
MONEY = {'实际支付金额', '价税合计（小写）', '初始金额', '初始合计'}


def require(condition, message):
    if not condition:
        raise ValueError(message)


def rel_path(part):
    path = PurePosixPath(part)
    return str(path.parent / '_rels' / (path.name + '.rels'))


class Package:
    def __init__(self, data):
        with ZipFile(BytesIO(data)) as archive:
            require(len(archive.namelist()) == len(set(archive.namelist())), 'Excel 部件名称重复')
            self.parts = {name: archive.read(name) for name in archive.namelist()}
            self.strings = shared_strings(archive)
            review_metadata(archive, self.strings)
        self.documents = {}

    def xml(self, part):
        if part not in self.documents:
            try:
                self.documents[part] = XML.fromstring(self.parts[part], XML.XMLParser(resolve_entities=False))
            except XML.XMLSyntaxError as error:
                raise ValueError(f'工作簿 XML 部件无效：{part}') from error
        return self.documents[part]

    def relationships(self, part):
        name = rel_path(part)
        if name not in self.parts:
            return ()
        return self.xml(name)

    def related(self, part, role, identity=None):
        from posixpath import join, normpath

        rel = next((node for node in self.relationships(part)
                    if (identity is None or node.get('Id') == identity)
                    and node.get('Type', '').endswith('/' + role)), None)
        if rel is None:
            return None
        require(rel.get('TargetMode') != 'External', f'Excel 的 {role} 部件应位于工作簿内部')
        target = rel.get('Target')
        return target.lstrip('/') if target.startswith('/') else normpath(join(str(PurePosixPath(part).parent), target))

    def write(self):
        output = BytesIO()
        with ZipFile(output, 'w', ZIP_DEFLATED) as target:
            for name in dict.fromkeys((*self.parts, *self.documents)):
                doc = self.documents.get(name)
                if doc is not None:
                    # Keep the original bytes for parts read but left unchanged.
                    old = self.parts.get(name)
                    if old is not None and XML.tostring(XML.fromstring(old)) == XML.tostring(doc):
                        target.writestr(name, old)
                    elif len(doc) or not name.endswith('.rels') or old is not None:
                        target.writestr(name, XML.tostring(doc, encoding='UTF-8', xml_declaration=True))
                else:
                    target.writestr(name, self.parts[name])
        return output.getvalue()


def col(address):
    return address.rstrip('0123456789')


def row_no(address):
    return int(address[len(col(address)):])


def formula(cell):
    return cell.findtext(S + 'f')


class Sheet:
    def __init__(self, package, kind, part):
        self.package, self.kind, self.part = package, kind, part
        self.doc = package.xml(part)
        self.grid = self.doc.find(S + 'sheetData')
        self.rows = {int(index): row for index, row in workbook_rows(self.doc, package.strings).items()}
        self.cells = {cell.get('r'): cell for cell in self.grid.iter(S + 'c')}
        self.columns = {name: column for column, name in self.rows.get(1, {}).items() if name}
        if kind == 'summary':
            return
        identity = '来源文件编号' if kind == 'unclassified' else '记录编号'
        headers = HEADERS[kind]
        if kind != 'unclassified' and BATCH_NUMBER in self.columns:
            header_fn = invoice_headers if kind == 'invoice' else screenshot_headers
            headers = header_fn(BUYER_LAYOUT if INCLUSION_VALUE in self.columns else RECORD_LAYOUT, True)
        require(tuple(self.rows.get(1, {}).get(xl_col_to_name(i)) for i in range(len(headers))) == headers,
                f'{TABLES[kind]} 的工作表列结构无效')
        id_column = self.columns[identity]
        self.records = {index: values[id_column] for index, values in self.rows.items()
                        if index > 1 and values.get(id_column)}
        self.last = max(self.records, default=1)
        self.table_path = self.related('table', 'tableParts/tablePart')
        self.table = package.xml(self.table_path)
        self.links = self.read_links()
        require(len(self.records) == len(set(self.records.values()))
                and set(self.records) == set(range(2, self.last + 1)),
                f'{TABLES[kind]} 的记录编号重复或表格包含空行')
        require(self.table.get('name') == TABLES[kind]
                and self.table.get('ref') == f'A1:{xl_col_to_name(len(headers) - 1)}{max(2, self.last)}'
                and self.table.find(S + 'autoFilter').get('ref') == self.table.get('ref'),
                f'{TABLES[kind]} 的表格范围或筛选无效')
        if kind != 'unclassified':
            controls = self.read_controls()
            indices = set()
            for index in self.records:
                position = int(self.get(index, CHECKBOX_INDEX)) + 1
                require(2 <= position <= self.last and position not in indices, '复选框存储索引无效')
                require(self.get(index, REVIEW) in REVIEW_STATES, '历史人工审核状态无效')
                require(all(self.cells[self.columns[field] + str(index)].find(S + 'f') is not None
                            for field in checkbox_fields(kind)), '历史复选框公式缺失')
                indices.add(position)
                for field in checkbox_fields(kind):
                    target = self.columns[checkbox_value_column(field)] + str(position)
                    grouped = field == INCLUDE and RECORD_GROUP in self.columns and self.get(index, RECORD_GROUP)
                    require(controls.get(self.columns[field] + str(index)) == (None if grouped else target)
                            and self.cells[target].get('t') == 'b', '历史复选框链接无效')

    def get(self, index, field):
        return self.rows[index].get(self.columns[field])

    def related(self, role, tags=None):
        if tags is None:
            return self.package.related(self.part, role)
        ref = self.doc.find('/'.join(S + tag for tag in tags.split('/')))
        return self.package.related(self.part, role, ref.get(REL_ID)) if ref is not None else None

    def read_links(self):
        targets = {node.get('Id'): node for node in self.package.relationships(self.part)}
        links = {}
        for link in self.doc.findall(f'{S}hyperlinks/{S}hyperlink'):
            address = link.get('ref')
            if col(address) != self.columns['源文件']:
                continue
            target = targets[link.get(REL_ID)]
            require(not link.get('location') and target.get('TargetMode') == 'External'
                    and target.get('Type').endswith('/hyperlink'), '源文件链接无效')
            require(address not in links, '源文件链接重复')
            links[address] = unquote(target.get('Target')).replace(chr(92), '/')
        return links

    def evidence(self, index):
        return self.links.get(self.columns['源文件'] + str(index), '')

    def read_controls(self):
        path = self.related('vmlDrawing', 'legacyDrawing')
        if path is None:
            return {}
        controls = {}
        for node in self.package.xml(path).iter(VML_EXCEL + 'ClientData'):
            if node.get('ObjectType') == 'Checkbox':
                column, _, row, *_ = map(int, node.findtext(VML_EXCEL + 'Anchor').split(','))
                ref = xl_col_to_name(column) + str(row + 1)
                require(ref not in controls, '复选框位置重复')
                controls[ref] = node.findtext(VML_EXCEL + 'FmlaLink').replace('$', '')
        return controls


class Workbook:
    def __init__(self, data):
        self.package = Package(data)
        self.path = 'xl/workbook.xml'
        self.doc = self.package.xml(self.path)
        nodes = self.doc.findall(f'{S}sheets/{S}sheet')
        visible = [node for node in nodes if node.get('state', 'visible') == 'visible']
        require(tuple(node.get('name') for node in visible) == SHEET_NAMES,
                '完成表缺少当前版本的五张可见工作表')
        self.sheets = {kind: Sheet(self.package, kind, self.package.related(self.path, 'worksheet', node.get(REL_ID)))
                       for kind, node in zip(SHEET_KINDS, visible)}
        self.validate_formulas()

    def validate_formulas(self):
        summary = self.sheets['summary']
        for address in ('A10', 'F10', 'I10', 'N10', 'H13', 'R13', 'F28', 'L28', 'R28', 'A37'):
            require(address in summary.cells and formula(summary.cells[address]), '完成表统计公式缺失')
        for sheet in self.sheets.values():
            require(not any(cell.get('t') == 'e' or '#REF!' in (formula(cell) or '')
                            for cell in sheet.cells.values()), '完成表包含 Excel 公式错误')

    def file_history(self):
        flags = []
        keys = [xl_col_to_name(22 + i) for i in range(len(FILE_METRICS))]
        for index, row in sorted(self.sheets['summary'].rows.items()):
            if not any(row.get(key) is not None for key in keys):
                continue
            values = [row.get(key) for key in keys]
            require(index == len(flags) + 1 and set(values) <= {'0', '1'}, '完成表的文件统计辅助数据无效')
            fingerprint = row.get('AB')
            if fingerprint:
                require(re.fullmatch(r'SRC-\d+:[a-f0-9]{64}', fingerprint), '历史图片 SHA-256 记录无效')
            flags.append((row.get('V'), [int(value) for value in values], fingerprint))
        return flags

    def source_records(self, output):
        records, sources = {}, {}
        for kind, sheet in self.sheets.items():
            if kind not in DETAIL_SHEETS:
                continue
            records[kind] = []
            for index, identifier in sheet.records.items():
                source_id = (sheet.get(index, '来源文件编号') if kind in IMAGE_TABLES else identifier)
                source_id = 'SRC-' + source_id.split('-')[1]
                path = sheet.evidence(index)
                if path:
                    require(PurePosixPath(path).parts[:1] == ('证据文件',), f'{identifier} 的证据链接路径无效')
                    if source_id not in sources:
                        safe_evidence(output, path)
                else:
                    require(sheet.get(index, '源文件') == '证据不可用', f'{identifier} 缺少证据链接')
                require(sources.setdefault(source_id, path) == path, '同一来源编号的证据链接不一致')
                cells = {name: sheet.get(index, name) for name in sheet.columns}
                for name in MONEY & cells.keys():
                    value = cells[name]
                    if value is not None and sheet.cells[sheet.columns[name] + str(index)].get('t', 'n') == 'n':
                        cells[name] = float(value)
                records[kind].append({'cells': cells, 'evidence': path, 'source_id': source_id})
        shelf = self.sheets['unclassified']
        for index in shelf.records:
            path = shelf.evidence(index)
            if path:
                require(PurePosixPath(path).parts[:1] == ('证据文件',), '待分类证据链接路径无效')
                safe_evidence(output, path)
            else:
                require(shelf.get(index, '源文件') == '证据不可用', '待分类记录缺少证据链接')
        return records


def xml_key(node):
    return node.tag, sorted(node.attrib.items()), node.text, tuple(xml_key(child) for child in node)


class Styles:
    """Import only referenced styles, retaining every existing style index."""

    def __init__(self, workbook, donor):
        self.target = workbook.package.xml('xl/styles.xml')
        self.source = donor.package.xml('xl/styles.xml')
        self.mapped = {}

    def number_format(self, index):
        if int(index) < 164:
            return index
        source = self.source.find(f'{S}numFmts/{S}numFmt[@numFmtId="{index}"]')
        group = self.target.find(S + 'numFmts')
        if group is None:
            group = XML.Element(S + 'numFmts', count='0')
            self.target.insert(0, group)
        for item in group:
            if item.get('formatCode') == source.get('formatCode'):
                return item.get('numFmtId')
        identity = str(max([163, *(int(item.get('numFmtId')) for item in group)]) + 1)
        XML.SubElement(group, S + 'numFmt', numFmtId=identity, formatCode=source.get('formatCode'))
        group.set('count', str(len(group)))
        return identity

    def get(self, index, role='cellXfs'):
        key = role, int(index)
        if key not in self.mapped:
            node = deepcopy(self.source.find(S + role)[int(index)])
            if role in ('cellXfs', 'cellStyleXfs'):
                for field, resource in [('fontId', 'fonts'), ('fillId', 'fills'), ('borderId', 'borders'),
                                        ('xfId', 'cellStyleXfs')]:
                    if field in node.attrib:
                        node.set(field, self.get(node.get(field), resource))
                if 'numFmtId' in node.attrib:
                    node.set('numFmtId', self.number_format(node.get('numFmtId')))
            group = self.target.find(S + role)
            signature = xml_key(node)
            position = next((i for i, item in enumerate(group) if xml_key(item) == signature), len(group))
            if position == len(group):
                group.append(node)
                group.set('count', str(len(group)))
            self.mapped[key] = str(position)
        return self.mapped[key]


def preserve_cell_styles(previous, data):
    """Reapply presentation to regenerated rows by stable ID, using no historical cell values."""
    current = Workbook(data)
    styles = Styles(current, previous)
    for kind, old in previous.sheets.items():
        if kind not in EDITABLE:
            continue
        new = current.sheets[kind]
        indexes = {identifier: row for row, identifier in new.records.items()}
        for old_row, identifier in old.records.items():
            new_row = indexes[identifier]
            for field in (*EDITABLE[kind], REVIEW):
                if field not in old.columns or field not in new.columns:
                    continue
                if field == INCLUDE and RECORD_GROUP in new.columns and new.get(new_row, RECORD_GROUP):
                    continue
                old_cell = old.cells.get(old.columns[field] + str(old_row))
                new_cell = new.cells.get(new.columns[field] + str(new_row))
                if old_cell is not None and new_cell is not None and old_cell.get('s') is not None:
                    new_cell.set('s', styles.get(old_cell.get('s')))
    return current.package.write()
