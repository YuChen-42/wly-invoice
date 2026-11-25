"""Append to the managed workbook while retaining its original OOXML parts."""

from collections import Counter, defaultdict
from copy import deepcopy
from io import BytesIO
from pathlib import PurePosixPath
import re
from urllib.parse import unquote
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree as XML
import xlsxwriter
from xlsxwriter.utility import xl_cell_to_rowcol, xl_col_to_name

from invoice import (
    MAIN_NS as S, REL_ID, conflict_reasons, digest, duplicate_partitions, row_count,
    safe_evidence, shared_strings, workbook_rows,
)
from workbook import (
    BUSINESS_REVIEW_LAYOUT, CHECKBOX_INDEX, DETAIL_SHEETS, EDITABLE, FILE_METRICS,
    IMAGE_TABLES, INCLUDE, INVOICE_CHECKBOX, REPEAT, REVIEW, REVIEW_FIELDS, REVIEW_STATES,
    ROW_KEY, SHEET_NAMES, UNCLASSIFIED, VML, VML_EXCEL, VML_OFFICE,
    canonical_data, checkbox_fields, checkbox_value_column, detail_records,
    evidence_link_target, file_flags, formats, invoice_headers, record_id,
    render_workbook, screenshot_headers, summary_sheet,
)


PACKAGE_NS = '{http://schemas.openxmlformats.org/package/2006/relationships}'
TYPES_NS = '{http://schemas.openxmlformats.org/package/2006/content-types}'
OFFICE_REL = REL_ID.split('}')[0][1:] + '/'
SHEET_KINDS = ('summary', 'screenshot', 'invoice', 'unclassified', 'nonstandard')
HEADERS = {'screenshot': screenshot_headers(BUSINESS_REVIEW_LAYOUT, True),
           'nonstandard': screenshot_headers(BUSINESS_REVIEW_LAYOUT, True),
           'invoice': invoice_headers(BUSINESS_REVIEW_LAYOUT, True), 'unclassified': UNCLASSIFIED}
TABLES = {**IMAGE_TABLES, 'invoice': 'InvoiceRows', 'unclassified': 'UnclassifiedFiles'}
MONEY = {'实际支付金额', '价税合计（小写）', '初始金额', '初始合计'}
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'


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
        self.documents = {}

    def xml(self, part):
        if part not in self.documents:
            try:
                self.documents[part] = XML.fromstring(self.parts[part], XML.XMLParser(resolve_entities=False))
            except XML.XMLSyntaxError as error:
                raise ValueError(f'工作簿 XML 部件无效：{part}') from error
        return self.documents[part]

    def set(self, part, doc):
        self.documents[part] = doc
        return doc

    def relationships(self, part):
        name = rel_path(part)
        if name not in self.parts and name not in self.documents:
            return self.set(name, XML.Element(PACKAGE_NS + 'Relationships', nsmap={None: PACKAGE_NS[1:-1]}))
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

    def link(self, part, role, target, external=False):
        rels = self.relationships(part)
        ids = {r.get('Id') for r in rels}
        index = len(ids) + 1
        while f'rId{index}' in ids:
            index += 1
        identity = f'rId{index}'
        attributes = {'Id': identity, 'Type': OFFICE_REL + role, 'Target': target}
        if external:
            attributes['TargetMode'] = 'External'
        XML.SubElement(rels, PACKAGE_NS + 'Relationship', attributes)
        return identity

    def add_related(self, part, role, source, document):
        original = PurePosixPath(source)
        index = 1
        while True:
            name = str(original.with_stem(f'invoice-{index}'))
            if name not in self.parts and name not in self.documents:
                break
            index += 1
        self.set(name, document)
        if role == 'comments':
            XML.SubElement(self.xml('[Content_Types].xml'), TYPES_NS + 'Override',
                           PartName='/' + name,
                           ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml')
        else:
            types = self.xml('[Content_Types].xml')
            if not any(node.get('Extension') == 'vml' for node in types):
                XML.SubElement(types, TYPES_NS + 'Default', Extension='vml',
                               ContentType='application/vnd.openxmlformats-officedocument.vmlDrawing')
        return self.link(part, role, '/' + name)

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


def cell_value(cell, value, kind=None):
    if kind is None:
        cell.attrib.pop('t', None)
    else:
        cell.set('t', kind)
    for old in cell.findall(S + 'v') + cell.findall(S + 'is'):
        cell.remove(old)
    if value is not None:
        if kind == 'inlineStr':
            container = XML.Element(S + 'is')
            node = XML.SubElement(container, S + 't', {XML_SPACE: 'preserve'})
        else:
            container = node = XML.Element(S + 'v')
        node.text = value
        extension = cell.find(S + 'extLst')
        cell.insert(cell.index(extension) if extension is not None else len(cell), container)


def inline(cell, strings):
    if cell.get('t') == 's':
        cell_value(cell, strings[int(cell.findtext(S + 'v'))], 'inlineStr')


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
                    require(controls.get(self.columns[field] + str(index)) == target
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
        self.sheet_kinds = {index: SHEET_KINDS[visible.index(node)] for index, node in enumerate(nodes)
                            if node in visible}
        self.unknown_fields = {}
        metadata = next((node for node in nodes if node.get('name') == '_HTML_Review'), None)
        if metadata is not None:
            part = self.package.related(self.path, 'worksheet', metadata.get(REL_ID))
            rows = workbook_rows(self.package.xml(part), self.package.strings)
            require(rows.get('1') == {'A': '版本', 'B': '1'}
                    and rows.get('2') == {'A': '工作表类型', 'B': '记录编号', 'C': '无法确定字段'},
                    '人工审核字段元数据无效')
            for number, row in rows.items():
                if int(number) <= 2:
                    continue
                key = row['A'], row['B']
                fields = row['C'].split(',')
                require(key[0] in REVIEW_FIELDS and set(fields) <= REVIEW_FIELDS[key[0]].keys()
                        and key not in self.unknown_fields, '人工审核字段元数据无效')
                self.unknown_fields[key] = fields
        self.validate_formulas()

    def validate_formulas(self):
        summary = self.sheets['summary']
        for address in ('A10', 'F10', 'I10', 'N10', 'H13', 'R13', 'F28', 'L28', 'R28', 'A37'):
            require(address in summary.cells and formula(summary.cells[address]), '完成表统计公式缺失')
        for sheet in self.sheets.values():
            require(not any(cell.get('t') == 'e' or '#REF!' in (formula(cell) or '')
                            for cell in sheet.cells.values()), '完成表包含 Excel 公式错误')

    def next_ids(self):
        summary = self.sheets['summary']
        sources = [int(value[4:]) for row in summary.rows.values()
                   if (value := row.get('V')) and re.fullmatch(r'SRC-\d+', value)]
        nonstandard = []
        for kind, sheet in self.sheets.items():
            if kind == 'summary':
                continue
            for index, identifier in sheet.records.items():
                if kind == 'nonstandard':
                    nonstandard.append(int(identifier[4:]))
                prefix = sheet.get(index, '来源文件编号') if kind in IMAGE_TABLES else identifier
                sources.append(int(prefix.split('-')[1]))
        return max(sources, default=0) + 1, max(nonstandard, default=0) + 1

    def file_history(self):
        flags = []
        for index, row in sorted(self.sheets['summary'].rows.items()):
            keys = [xl_col_to_name(22 + i) for i in range(len(FILE_METRICS))]
            if not any(row.get(key) is not None for key in keys):
                continue
            values = [row.get(key) for key in keys]
            require(index == len(flags) + 1 and set(values) <= {'0', '1'}, '完成表的文件统计辅助数据无效')
            fingerprint = row.get('AB')
            if fingerprint:
                require(re.fullmatch(r'SRC-\d+:[a-f0-9]{64}', fingerprint), '历史图片 SHA-256 记录无效')
            flags.append((row.get('V'), [int(value) for value in values], fingerprint))
        return flags

    def canonical(self, roots):
        records, sources = {}, {}
        for kind, sheet in self.sheets.items():
            if kind not in DETAIL_SHEETS:
                continue
            records[kind] = []
            fields = {**REVIEW_FIELDS[kind], 'status': REVIEW, 'id': '记录编号'}
            for index, identifier in sheet.records.items():
                source_id = (sheet.get(index, '来源文件编号') if kind in IMAGE_TABLES else identifier)
                source_id = 'SRC-' + source_id.split('-')[1]
                path = sheet.evidence(index)
                if path:
                    require(PurePosixPath(path).parts[:1] == ('证据文件',), f'{identifier} 的证据链接路径无效')
                    if source_id not in sources:
                        locate_evidence(roots, path)
                else:
                    require(sheet.get(index, '源文件') == '证据不可用', f'{identifier} 缺少证据链接')
                source = sources.setdefault(source_id, {'path': path, 'name': PurePosixPath(path).name or '证据不可用'})
                require(source['path'] == path, '同一来源编号的证据链接不一致')
                cells = {name: sheet.get(index, name) for name in sheet.columns}
                for name in MONEY & cells.keys():
                    value = cells[name]
                    if value is not None and sheet.cells[sheet.columns[name] + str(index)].get('t', 'n') == 'n':
                        cells[name] = float(value)
                position = int(cells[CHECKBOX_INDEX]) + 1
                for field in checkbox_fields(kind):
                    cells[field] = sheet.get(position, checkbox_value_column(field)) == '1'
                excel = {'sheet': DETAIL_SHEETS[kind], 'row': index,
                         'cells': {field: sheet.columns[name] + str(index) for field, name in fields.items()}}
                unknown = self.unknown_fields.get((kind, identifier), [])
                if not unknown and cells[REVIEW] in (REVIEW_STATES[3], REVIEW_STATES[4]):
                    unknown = [field for field, name in REVIEW_FIELDS[kind].items() if cells[name] is None]
                records[kind].append({'cells': cells, 'source': source, 'entry': {'id': source_id},
                                      'excel': excel, 'unknown': unknown})
        for index in self.sheets['unclassified'].records:
            shelf = self.sheets['unclassified']
            path = shelf.evidence(index)
            if path:
                require(PurePosixPath(path).parts[:1] == ('证据文件',), '待分类证据链接路径无效')
                locate_evidence(roots, path)
            else:
                require(shelf.get(index, '源文件') == '证据不可用', '待分类记录缺少证据链接')
        return {'records': records, 'sources': sources}


def locate_evidence(roots, relative):
    for root in roots:
        if (root / relative).exists():
            return safe_evidence(root, relative)
    raise ValueError(f'证据不存在：{relative}')


def historical_sources(canonical, root, fingerprints):
    sources = {}
    for kind, records in canonical['records'].items():
        for record in records:
            source_id = record['entry']['id']
            source = sources.get(source_id)
            cells, path = record['cells'], record['source']['path']
            if source is None:
                source = sources[source_id] = {'id': source_id, 'kind': kind, 'path': f'{source_id}/{record["source"]["name"]}',
                                               'orders': [], 'issues': [], 'historic': True, 'old_groups': set()}
                if kind == 'invoice':
                    money = cells['价税合计（小写）']
                    source.update(number=cells['发票号码'], items=(cells['项目名称'] or '').splitlines() or None,
                                  amount=str(money) if isinstance(money, (int, float)) else None)
                else:
                    source['platform'] = cells['平台名称']
                    source['sha256'] = fingerprints.get(source_id)
                    if source['sha256'] is None and path:
                        source['sha256'] = digest(safe_evidence(root, path))
            if kind != 'invoice':
                match = re.search(r':boundary:(.*)$', cells[ROW_KEY] or '')
                money = cells['初始金额']
                source['orders'].append((int(cells[CHECKBOX_INDEX]), {
                    'boundary': match[1] if match else None, 'amount': str(money) if money is not None else None,
                } if cells['订单拆分状态'] != '待人工拆分' else None))
            label = re.fullmatch(r'(重复组|重复冲突) (DUP-\d+)', cells[REPEAT] or '')
            if label:
                source['old_groups'].add((label[2], label[1] == '重复冲突'))
    for source in sources.values():
        if source['kind'] != 'invoice':
            source['orders'] = [order for _, order in sorted(source['orders'])] or None
            if source['orders'] == [None]:
                source['orders'] = None
    return list(sources.values())


def combine_groups(history, files):
    existing = {name for entry in history for name, _ in entry['old_groups']}
    number = max((int(name.split('-')[1]) for name in existing), default=0)
    used = set()
    groups = []
    for members in duplicate_partitions([*history, *files]):
        kind = 'invoice' if members[0]['kind'] == 'invoice' else 'screenshot'
        old = sorted({pair for entry in members for pair in entry.get('old_groups', set())})
        identity = next((name for name, _ in old if name not in used), None)
        if identity is None:
            number += 1
            identity = f'DUP-{number:03}'
        used.add(identity)
        reasons = conflict_reasons(kind, members)
        if any(conflict for _, conflict in old) and not reasons:
            reasons = ['历史重复冲突待人工核实']
        for entry in members:
            if not entry.get('historic'):
                entry['group'] = identity
                entry['issues'].extend(reasons)
        groups.append({'id': identity, 'kind': kind, 'sources': [entry['path'] for entry in members],
                       'record_count': sum(map(row_count, members)), 'conflict_reasons': reasons})
    return groups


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


def move_address(address, offset):
    head, index = re.fullmatch(r'(\$?[A-Z]+\$?)(\d+)', address).groups()
    return head + str(int(index) + offset)


def insert_child(doc, name, before):
    existing = doc.find(S + name)
    if existing is not None:
        return existing
    node = XML.Element(S + name)
    index = next((index for index, child in enumerate(doc) if child.tag in {S + tag for tag in before}), len(doc))
    doc.insert(index, node)
    return node


def sort_grid(grid):
    grid[:] = sorted(grid, key=lambda row: int(row.get('r')))
    for row in grid:
        cells = row.findall(S + 'c')
        others = [child for child in row if child.tag != S + 'c']
        row[:] = [*sorted(cells, key=lambda cell: xl_cell_to_rowcol(cell.get('r'))[1]), *others]
        # Spans are optional optimization hints for 16-row blocks. Remove stale hints.
        row.attrib.pop('spans', None)


def resize_sheet(doc, grid):
    dimension = doc.find(S + 'dimension')
    if dimension is not None:
        coordinates = [xl_cell_to_rowcol(cell.get('r')) for cell in grid.iter(S + 'c')]
        rows, columns = zip(*coordinates)
        dimension.set('ref', f'{xl_col_to_name(min(columns))}{min(rows) + 1}:'
                             f'{xl_col_to_name(max(columns))}{max(rows) + 1}')


def append_links(target, source, offset):
    links = source.doc.find(S + 'hyperlinks')
    if links is None:
        return
    anchor = insert_child(target.doc, 'hyperlinks',
                          ('printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks',
                           'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing',
                           'legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls',
                           'webPublishItems', 'tableParts', 'extLst'))
    relationships = {item.get('Id'): item for item in source.package.relationships(source.part)}
    for original in links:
        item = deepcopy(original)
        relationship = relationships[item.get(REL_ID)]
        item.set('ref', move_address(item.get('ref'), offset))
        item.set(REL_ID, target.package.link(target.part, 'hyperlink', relationship.get('Target'), external=True))
        anchor.append(item)


def append_comments(target, source, offset):
    path = source.related('comments')
    if path is None:
        return
    copy = deepcopy(source.package.xml(path))
    new = copy.find(S + 'commentList')
    for node in new:
        node.set('ref', move_address(node.get('ref'), offset))
    original = target.related('comments')
    if original is None:
        target.package.add_related(target.part, 'comments', path, copy)
        return
    doc = target.package.xml(original)
    authors = doc.find(S + 'authors')
    mapped = []
    for name in copy.find(S + 'authors'):
        position = next((i for i, item in enumerate(authors) if item.text == name.text), len(authors))
        if position == len(authors):
            authors.append(deepcopy(name))
        mapped.append(position)
    comments = doc.find(S + 'commentList')
    existing = {item.get('ref') for item in comments}
    for node in list(new):
        require(node.get('ref') not in existing, f'追加区域包含已有 Notes：{node.get("ref")}')
        node.set('authorId', str(mapped[int(node.get('authorId'))]))
        comments.append(node)


def vml_blocks(package):
    parts = [part for part in package.parts.keys() | package.documents.keys() if part.endswith('.vml')]
    for part in parts:
        for node in package.xml(part).iter(VML_OFFICE + 'idmap'):
            yield from map(int, re.findall(r'\d+', node.get('data', '')))


def append_vml(target, source, offset):
    path = source.related('vmlDrawing', 'legacyDrawing')
    if path is None:
        return
    source_doc = source.package.xml(path)
    original = target.related('vmlDrawing', 'legacyDrawing')
    doc = (target.package.xml(original) if original else
           XML.Element(source_doc.tag, nsmap=source_doc.nsmap))
    layout = doc.find(VML_OFFICE + 'shapelayout')
    if layout is None:
        layout = deepcopy(source_doc.find(VML_OFFICE + 'shapelayout'))
        layout.find(VML_OFFICE + 'idmap').set('data', '')
        doc.insert(0, layout)
    mapping = layout.find(VML_OFFICE + 'idmap')
    first = max(vml_blocks(target.package), default=0) + 1
    shapes = source_doc.findall(VML + 'shape')
    blocks = [mapping.get('data'), *(str(first + i) for i in range((len(shapes) + 1022) // 1023))]
    mapping.set('data', ','.join(filter(None, blocks)))
    types = {node.get('id') for node in doc.findall(VML + 'shapetype')}
    for node in source_doc.findall(VML + 'shapetype'):
        if node.get('id') not in types:
            doc.insert(len(types) + 1, deepcopy(node))
            types.add(node.get('id'))
    for position, node in enumerate(shapes):
        shape = deepcopy(node)
        identity = f'_x0000_s{(first + position // 1023) * 1024 + position % 1023 + 1}'
        shape.set('id', identity)
        if VML_OFFICE + 'spid' in shape.attrib:
            shape.set(VML_OFFICE + 'spid', identity)
        data = shape.find(VML_EXCEL + 'ClientData')
        anchor = data.find(VML_EXCEL + 'Anchor')
        if anchor is not None:
            parts = [int(value) for value in anchor.text.split(',')]
            parts[2] += offset
            parts[6] += offset
            anchor.text = ', '.join(map(str, parts))
        for tag in ('Row', 'FmlaLink'):
            element = data.find(VML_EXCEL + tag)
            if element is not None:
                element.text = str(int(element.text) + offset) if tag == 'Row' else move_address(element.text, offset)
        doc.append(shape)
    if original is None:
        identity = target.package.add_related(target.part, 'vmlDrawing', path, doc)
        node = insert_child(target.doc, 'legacyDrawing',
                            ('legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems',
                             'tableParts', 'extLst'))
        node.set(REL_ID, identity)


def control_range(sheet, node, end):
    text = node.text
    if not text:
        return
    for field in checkbox_fields(sheet.kind):
        storage = sheet.columns[checkbox_value_column(field)]
        text = re.sub(rf'(\${storage}\$2:\${storage}\$)\d+', rf'\g<1>{end}', text)
    node.text = text


def expand_rules(sheet, last):
    for node in sheet.doc.findall(S + 'conditionalFormatting') + sheet.doc.findall(
            f'{S}dataValidations/{S}dataValidation'):
        segments = node.get('sqref', '').split()
        for index, segment in enumerate(segments):
            if match := re.fullmatch(r'([A-Z]+)2(?::([A-Z]+)(\d+))?', segment):
                first, last_col, old = match.groups()
                end = max(last, int(old or 2))
                if end > int(old or 2):
                    segments[index] = f'{first}2:{last_col or first}{end}'
        if node.get('sqref') != ' '.join(segments):
            node.set('sqref', ' '.join(segments))


def append_sheet(target, source, styles):
    if not source.records:
        return
    offset = target.last - 1
    last = target.last + len(source.records)
    require(last <= 1048576, '补录将超过 Excel 工作表行数限制')
    target_end = xl_cell_to_rowcol(target.table.get('ref').split(':')[1])[1]
    existing_rows = {int(node.get('r')): node for node in target.grid}
    for original in list(source.grid)[1:]:
        node = deepcopy(original)
        index = int(node.get('r')) + offset
        node.set('r', str(index))
        if node.get('s') is not None:
            node.set('s', styles.get(node.get('s')))
        for cell in node.findall(S + 'c'):
            address = move_address(cell.get('r'), offset)
            cell.set('r', address)
            inline(cell, source.package.strings)
            if cell.get('s') is not None:
                cell.set('s', styles.get(cell.get('s')))
            if target.kind != 'unclassified':
                if col(address) == target.columns[CHECKBOX_INDEX]:
                    cell.find(S + 'v').text = str(index - 1)
                if (f := cell.find(S + 'f')) is not None:
                    control_range(target, f, last)
        if index in existing_rows:
            previous = existing_rows[index]
            new_columns = {col(cell.get('r')) for cell in node.findall(S + 'c')}
            for cell in previous.findall(S + 'c'):
                address = cell.get('r')
                if col(address) not in new_columns:
                    node.append(deepcopy(cell))
                else:
                    placeholder = (index == 2 and target.last == 1
                                   and (not target.rows[index].get(col(address)) or formula(cell)))
                    require(placeholder, f'{TABLES[target.kind]} 的追加区域包含已有单元格 {address}')
            target.grid.remove(previous)
        target.grid.append(node)
    table_ref = f'A1:{xl_col_to_name(target_end)}{last}'
    target.table.set('ref', table_ref)
    table_filter = target.table.find(S + 'autoFilter')
    table_filter.set('ref', table_ref)
    sort_state = table_filter.find(S + 'sortState')
    if sort_state is not None:
        for item in sort_state.iter():
            reference = item.get('ref', '')
            if ':' in reference and row_no(reference.split(':')[-1]) == target.last:
                item.set('ref', reference.rsplit(':', 1)[0] + ':' + move_address(reference.split(':')[-1], len(source.records)))
    if target.kind != 'unclassified':
        expand_rules(target, last)
        for cell in target.cells.values():
            if row_no(cell.get('r')) <= target.last and (f := cell.find(S + 'f')) is not None:
                control_range(target, f, last)
        for f in target.table.iter(S + 'calculatedColumnFormula'):
            control_range(target, f, last)
    append_links(target, source, offset)
    append_comments(target, source, offset)
    append_vml(target, source, offset)
    sort_grid(target.grid)
    resize_sheet(target.doc, target.grid)


def metric_file(source, index):
    identity, flags, _ = source
    kind = 'unclassified' if flags[0] else 'screenshot' if flags[1] else 'invoice' if flags[2] else None
    return {'id': identity or f'history-{index}', 'kind': kind, 'parse_failed': bool(flags[1] or flags[2]),
            'unsupported': bool(flags[3]), 'copy_failed': bool(flags[4]),
            'evidence': not identity, 'issues': []}


def calculated_records(canonical):
    records = canonical['records']
    order_rows = [record['cells'] for kind in IMAGE_TABLES for record in records[kind]]
    invoices = [record['cells'] for record in records['invoice']]
    for field, value, key in [('订单拆分状态', '待人工拆分', '拆分来源计数'),
                              ('平台名称', '待识别平台', '待识别来源计数')]:
        counts = Counter(row['来源文件编号'] for row in order_rows if row[field] == value)
        for row in order_rows:
            row[key] = 1 / counts[row['来源文件编号']] if row[field] == value else 0
    for row in order_rows:
        money, baseline = row['实际支付金额'], row['初始金额']
        row['金额识别状态'] = ('不适用' if row['订单拆分状态'] == '待人工拆分'
                           else '待人工核实' if not isinstance(money, (int, float))
                           else '人工已补齐' if not isinstance(baseline, (int, float))
                           else '识别正常' if money == baseline else '人工已修正')
    for row in invoices:
        row['解析状态'] = ('正常' if row['发票号码'] and row['项目名称']
                       and isinstance(row['价税合计（小写）'], (int, float)) else '待人工核实')
    return order_rows, invoices


STANDARD_RANGES = re.compile(r'(\$([S-Z]|AA)\$1:\$\2\$)\d+')


def update_summary(target, canonical, result, history, old_groups):
    cache = BytesIO()
    with xlsxwriter.Workbook(cache, {'strings_to_formulas': False, 'strings_to_urls': False}) as book:
        dashboard = book.add_worksheet()
        orders, invoices = calculated_records(canonical)
        summary_sheet(dashboard, {**result, 'files': [*map(metric_file, history, range(len(history))), *result['files']]},
                      orders, invoices, formats(book))
    data = Package(cache.getvalue())
    donor = Sheet(data, 'summary', 'xl/worksheets/sheet1.xml')
    rows = {int(row.get('r')): row for row in target.grid}
    for address, source in donor.cells.items():
        group, index = col(address), row_no(address)
        if group in ('S', 'T', 'U') or (group in ('V', 'W', 'X', 'Y', 'Z', 'AA', 'AB') and index > len(history)):
            current = target.cells.get(address)
            if current is None:
                if index not in rows:
                    rows[index] = XML.SubElement(target.grid, S + 'row', r=str(index))
                current = XML.SubElement(rows[index], S + 'c', r=address)
            fresh = deepcopy(source)
            inline(fresh, data.strings)
            cell_value(current, (fresh.findtext(S + 'is/' + S + 't') if fresh.get('t') == 'inlineStr'
                                 else fresh.findtext(S + 'v')), fresh.get('t'))
        elif address == 'M6':
            cell_value(target.cells[address], donor.rows[index][group], 'inlineStr')
        elif (f := source.find(S + 'f')) is not None:
            current = target.cells.get(address)
            if current is None or (previous := current.find(S + 'f')) is None:
                continue
            # Keep custom formulas. Match the standard expression independent of its previous range.
            reference = lambda text: STANDARD_RANGES.sub(r'\g<1>*', (text or '').replace(' ', ''))
            if reference(previous.text) == reference(f.text):
                if STANDARD_RANGES.search(f.text):
                    previous.text = f.text
                cell_value(current, source.findtext(S + 'v'), source.get('t'))
    for index in range(len(result['groups']) + 1, old_groups + 1):
        for group in ('S', 'T', 'U'):
            if (cell := target.cells.get(group + str(index))) is not None:
                cell.getparent().remove(cell)
    sort_grid(target.grid)
    resize_sheet(target.doc, target.grid)


def check_appended(previous, current, result, roots):
    expected = canonical_data(result)['records']
    for kind, before in previous.sheets.items():
        if kind == 'summary':
            continue
        after = current.sheets[kind]
        ids = [record['cells']['记录编号'] for record in expected.get(kind, [])]
        if kind == 'unclassified':
            ids = [entry['id'] for entry in result['files'] if entry.get('kind') == kind]
        require(list(after.records.values()) == [*before.records.values(), *ids], '补录后记录数量或编号不符')
        for index in before.records:
            require(before.evidence(index) == after.evidence(index), '历史证据链接被修改')
            require(before.rows[index] == after.rows[index], '历史单元格值被修改')
        def notes(sheet):
            part = sheet.related('comments')
            if part is None:
                return {}
            doc = sheet.package.xml(part)
            authors = [item.text for item in doc.find(S + 'authors')]
            return {item.get('ref'): (authors[int(item.get('authorId'))], xml_key(item.find(S + 'text')))
                    for item in doc.iter(S + 'comment')}

        after_notes = notes(after)
        require(all(after_notes.get(address) == note for address, note in notes(before).items()),
                '历史单元格 Notes 或作者被修改')
        for address, cell in before.cells.items():
            if row_no(address) not in before.records:
                continue
            new = after.cells[address]
            require(cell.get('s') == new.get('s') and cell.get('t') == new.get('t'), '历史单元格格式被修改')
            old_formula = formula(cell)
            new_formula = formula(new)
            if old_formula is not None and new_formula != old_formula:
                f = deepcopy(cell.find(S + 'f'))
                control_range(before, f, after.last)
                require(f.text == new_formula, '历史公式被修改')
        for offset, record in enumerate(expected.get(kind, []), before.last + 1):
            for field, value in record['cells'].items():
                actual = after.get(offset, field)
                if isinstance(value, bool):
                    if field in checkbox_fields(kind):
                        actual = after.get(offset, checkbox_value_column(field))
                    expected_value = str(int(value))
                elif field in MONEY and isinstance(value, (int, float)):
                    actual = float(actual) if actual is not None else None
                    expected_value = value
                else:
                    expected_value = value
                require(actual == expected_value, f'新增记录的 {field} 与解析结果不符')
            require(after.evidence(offset) == record['source']['path'], '新增证据链接与来源不符')
        if kind == 'unclassified':
            for index, entry in enumerate((e for e in result['files'] if e.get('kind') == kind), before.last + 1):
                require(after.get(index, '异常原因') == '\n'.join(entry['issues'])[:32767]
                        and after.evidence(index) == entry.get('evidence', ''), '新增待分类记录不完整')
    for entry in result['files']:
        if entry.get('evidence'):
            path = locate_evidence(roots, entry['evidence'])
            require(entry.get('original_sha256') == digest(path), '新增证据与原件内容不符')


def append_workbook(old_bytes, staging, output, result):
    previous = Workbook(old_bytes)
    current = Workbook(old_bytes)
    roots = (staging, output)
    baseline = previous.canonical((output,))
    history = previous.file_history()
    fingerprints = dict(entry[2].split(':', 1) for entry in history if entry[2])
    result['groups'] = combine_groups(historical_sources(baseline, output, fingerprints), result['files'])
    if not result['files']:
        return old_bytes, baseline
    donor = Workbook(render_workbook(canonical_data(result), staging))
    styles = Styles(current, donor)
    for kind, target in current.sheets.items():
        if kind != 'summary':
            append_sheet(target, donor.sheets[kind], styles)
    for name in current.doc.findall(f'{S}definedNames/{S}definedName'):
        kind = current.sheet_kinds.get(int(name.get('localSheetId', '0')))
        if name.get('name') == '_xlnm.Print_Area' and kind in TABLES and donor.sheets[kind].records:
            sheet = current.sheets[kind]
            end = max(2, sheet.last + len(donor.sheets[sheet.kind].records))
            if re.fullmatch(r".+!\$A\$1:\$[A-Z]+\$\d+", name.text or ''):
                name.text = re.sub(r'\d+$', str(end), name.text)
    calc = current.doc.find(S + 'calcPr')
    if calc is not None:
        calc.set('fullCalcOnLoad', '1')
    # Reload before calculating totals so current row indexes include both batches.
    combined = Workbook(current.package.write())
    canonical = combined.canonical(roots)
    old_groups = max((index for index, row in previous.sheets['summary'].rows.items() if row.get('S')), default=0)
    update_summary(combined.sheets['summary'], canonical, result, history, old_groups)
    data = combined.package.write()
    check_appended(previous, Workbook(data), result, roots)
    return data, canonical
