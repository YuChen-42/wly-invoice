"""Apply regenerated invoice data to a completed workbook's OOXML template."""

from copy import deepcopy
from io import BytesIO
from posixpath import dirname, relpath
from types import SimpleNamespace
from zipfile import ZipFile

from lxml import etree as XML
from xlsxwriter.utility import xl_cell_to_rowcol, xl_rowcol_to_cell

from invoice import (
    MAIN_NS as S, REL_ID, checkbox_controls, shared_strings, sheet_notes, sheet_relationships,
    workbook_rows,
)
from workbook import REVIEW_META_SHEET, SHEET_NAMES, VML_EXCEL
from workbook_history import Package, Styles, col, rel_path, require, row_no, xml_key


CORE = 'xl/workbook.xml'
CONTENT = '[Content_Types].xml'
APP_PROPERTIES = 'docProps/app.xml'
APP_NS = '{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}'
CT = '{http://schemas.openxmlformats.org/package/2006/content-types}'
R = '{http://schemas.openxmlformats.org/package/2006/relationships}'
ROLE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
DRAWING = '{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}'
MANAGED = ('hyperlink', 'comments', 'vmlDrawing', 'table')
REGENERATED = ('dimension', 'cols', 'sheetData', 'autoFilter', 'mergeCells', 'conditionalFormatting',
               'dataValidations', 'hyperlinks', 'legacyDrawing', 'tableParts')
SHEET_ORDER = ('sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr',
               'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter', 'sortState', 'dataConsolidate',
               'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations',
               'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks',
               'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing',
               'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems',
               'tableParts', 'extLst')


def worksheets(package):
    return {node.get('name'): (node, package.related(CORE, 'worksheet', node.get(REL_ID)))
            for node in package.xml(CORE).findall(f'{S}sheets/{S}sheet')}


def rels(package, part):
    name = rel_path(part)
    if name not in package.parts and name not in package.documents:
        package.documents[name] = XML.Element(R + 'Relationships', nsmap={None: R[1:-1]})
    return package.xml(name)


def add_relationship(doc, role, target, mode=None):
    used = {node.get('Id') for node in doc}
    index = next(index for index in range(1, len(used) + 2) if f'rId{index}' not in used)
    relation = XML.SubElement(doc, R + 'Relationship', Id=f'rId{index}', Type=ROLE + role, Target=target)
    if mode:
        relation.set('TargetMode', mode)
    return relation.get('Id')


def remove_part(package, part):
    package.parts.pop(part, None)
    package.documents.pop(part, None)
    for node in package.xml(CONTENT).findall(f'{CT}Override[@PartName="/{part}"]'):
        node.getparent().remove(node)


def add_part(package, donor, source, target, doc):
    package.documents[target] = doc
    types = package.xml(CONTENT)
    override = donor.xml(CONTENT).find(f'{CT}Override[@PartName="/{source}"]')
    if override is not None:
        XML.SubElement(types, CT + 'Override', PartName='/' + target, ContentType=override.get('ContentType'))
    else:
        extension = source.rsplit('.', 1)[1]
        if types.find(f'{CT}Default[@Extension="{extension}"]') is None:
            default = donor.xml(CONTENT).find(f'{CT}Default[@Extension="{extension}"]')
            types.insert(0, deepcopy(default))


def unused_part(package, source):
    stem, extension = source.rsplit('.', 1)
    number = 1
    while (name := f'{stem}-historical-{number}.{extension}') in package.parts or name in package.documents:
        number += 1
    return name


def set_section(doc, section):
    order = {S + name: index for index, name in enumerate(SHEET_ORDER)}
    index = order[section.tag]
    for current in doc:
        if order.get(current.tag, len(order)) > index:
            current.addprevious(section)
            return
    doc.append(section)


def column_styles(doc):
    return {index: node for node in doc.findall(f'{S}cols/{S}col')
            for index in range(int(node.get('min')), int(node.get('max')) + 1)}


def preserve_geometry(cols, previous, old_headers, new_headers):
    old = column_styles(previous)
    prior = {header: old.get(xl_cell_to_rowcol(column + '1')[1] + 1)
             for column, header in old_headers.items() if header is not None}
    by_index = {xl_cell_to_rowcol(column + '1')[1] + 1: prior.get(header)
                for column, header in new_headers.items()}
    updated = []
    for node in cols:
        for index in range(int(node.get('min')), int(node.get('max')) + 1):
            original = by_index.get(index) if new_headers else old.get(index)
            current = deepcopy(node if original is None else original)
            for attr in ('hidden', 'collapsed'):
                current.attrib.pop(attr, None)
                if attr in node.attrib:
                    current.set(attr, node.get(attr))
            current.set('min', str(index))
            current.set('max', str(index))
            if updated and {k: v for k, v in current.attrib.items() if k not in ('min', 'max')} == {
                    k: v for k, v in updated[-1].attrib.items() if k not in ('min', 'max')}:
                updated[-1].set('max', str(index))
            else:
                updated.append(current)
    cols[:] = updated


def mapped_cells(doc, previous, donor, styles, strings):
    def headers(page, strings):
        return workbook_rows(page, strings).get('1', {})

    old_headers = headers(previous, strings) if previous is not None else {}
    new_headers = headers(doc, donor.strings) if old_headers else {}
    old_cells = {cell.get('r'): cell for cell in previous.iter(S + 'c')} if previous is not None else {}
    old_columns = {name: column for column, name in old_headers.items() if name is not None}
    by_column = {column: old_columns.get(name) for column, name in new_headers.items()}
    shared = donor.xml('xl/sharedStrings.xml') if 'xl/sharedStrings.xml' in donor.parts else ()
    for cell in doc.iter(S + 'c'):
        address = cell.get('r')
        number = row_no(address)
        field = by_column.get(col(address)) if new_headers else col(address)
        original = old_cells.get(f'{field}{number}')
        if new_headers and original is None and number > 1:
            original = old_cells.get(f'{field}2')
        if original is not None and original.get('s') is not None:
            cell.set('s', original.get('s'))
        elif cell.get('s') is not None:
            cell.set('s', styles.get(cell.get('s')))
        if cell.get('t') == 's':
            value = cell.find(S + 'v')
            string = shared[int(value.text)]
            cell.remove(value)
            cell.set('t', 'inlineStr')
            inline = XML.SubElement(cell, S + 'is')
            inline.extend(deepcopy(list(string)))
    for column in doc.findall(f'{S}cols/{S}col'):
        if column.get('style') is not None:
            column.set('style', styles.get(column.get('style')))
    for node in doc.iter(S + 'cfRule'):
        if node.get('dxfId') is not None:
            node.set('dxfId', styles.get(node.get('dxfId'), 'dxfs'))
    if old_headers and doc.find(S + 'cols') is not None:
        preserve_geometry(doc.find(S + 'cols'), previous, old_headers, new_headers)


def replace_attachments(package, donor, part, donor_part, updated, old_table):
    relationships = rels(package, part)
    for relation in list(relationships):
        role = relation.get('Type', '').rsplit('/', 1)[-1]
        if role not in MANAGED:
            continue
        if role != 'hyperlink':
            remove_part(package, package.related(part, role, relation.get('Id')))
        relationships.remove(relation)
    changed = {}
    for relation in donor.relationships(donor_part):
        role = relation.get('Type', '').rsplit('/', 1)[-1]
        if role == 'hyperlink':
            identity = add_relationship(relationships, role, relation.get('Target'), 'External')
        else:
            require(role in MANAGED, f'不支持的工作表关系：{role}')
            source = donor.related(donor_part, role, relation.get('Id'))
            node = deepcopy(donor.xml(source))
            if role == 'table':
                if old_table is not None:
                    node.set('id', old_table.get('id'))
                    style = old_table.find(S + 'tableStyleInfo')
                    if style is not None:
                        node.replace(node.find(S + 'tableStyleInfo'), deepcopy(style))
                else:
                    ids = [int(package.xml(name).get('id')) for name in
                           dict.fromkeys((*package.parts, *package.documents))
                           if name.startswith('xl/tables/') and name.endswith('.xml')]
                    node.set('id', str(max(ids, default=0) + 1))
            target = unused_part(package, source)
            add_part(package, donor, source, target, node)
            identity = add_relationship(relationships, role, relpath(target, dirname(part)))
        changed[relation.get('Id')] = identity
    for node in updated.iter():
        if identity := node.get(REL_ID):
            node.set(REL_ID, changed[identity])


def remove_saved_checkboxes(package, part, sheet):
    # Desktop editors save a DrawingML representation in addition to each VML checkbox.
    shape_ids = set()
    relationships = rels(package, part)
    relation_by_id = {node.get('Id'): node for node in relationships}
    for control in list(sheet.iter(S + 'control')):
        identity = control.get(REL_ID)
        prop = package.related(part, 'ctrlProp', identity) if identity else None
        if prop is None or package.xml(prop).get('objectType') != 'CheckBox':
            continue
        shape_ids.add(control.get('shapeId'))
        remove_part(package, prop)
        relationships.remove(relation_by_id[identity])
        node = control
        while node is not sheet and (parent := node.getparent()) is not None:
            parent.remove(node)
            if len(parent) or parent.tag not in (MC + 'Choice', MC + 'AlternateContent', S + 'controls'):
                break
            node = parent

    drawing = sheet.find(S + 'drawing')
    if not shape_ids or drawing is None:
        return
    identity = drawing.get(REL_ID)
    target = package.related(part, 'drawing', identity)
    if target is None:
        return
    doc = package.xml(target)
    for anchor in list(doc):
        if any(shape.get('id') in shape_ids for shape in anchor.iter(DRAWING + 'cNvPr')):
            doc.remove(anchor)
    if not len(doc):
        remove_part(package, target)
        relationships.remove(relation_by_id[identity])
        sheet.remove(drawing)


def update_print_areas(package, donor):
    doc = package.xml(CORE)
    sections = doc.find(S + 'definedNames')
    donor_sections = donor.xml(CORE).find(S + 'definedNames')
    if donor_sections is None:
        return
    if sections is None:
        sections = XML.Element(S + 'definedNames')
        doc.find(S + 'sheets').addnext(sections)
    indexes = {name: index for index, name in enumerate(worksheets(package))}
    for node in donor_sections:
        if node.get('name') not in ('_xlnm.Print_Area', '_xlnm.Print_Titles'):
            continue
        sheet_name = node.text.split('!', 1)[0].strip("'")
        index = str(indexes[sheet_name])
        existing = sections.find(f'{S}definedName[@name="{node.get("name")}"][@localSheetId="{index}"]')
        if existing is not None:
            existing.text = node.text
        else:
            new = deepcopy(node)
            new.set('localSheetId', index)
            sections.append(new)


def activate_overview(package):
    sheets = worksheets(package)
    overview = SHEET_NAMES[0]
    for view in package.xml(CORE).findall(f'{S}bookViews/{S}workbookView'):
        active = str(list(sheets).index(overview))
        view.set('activeTab', active)
        view.set('firstSheet', active)
    for name, (_, part) in sheets.items():
        for view in package.xml(part).findall(f'{S}sheetViews/{S}sheetView'):
            if name == overview:
                view.set('tabSelected', '1')
            else:
                view.attrib.pop('tabSelected', None)


def compact_strings(package):
    part = package.related(CORE, 'sharedStrings')
    if part is None:
        return
    strings = package.xml(part)
    cells = [cell for _, sheet in worksheets(package).values()
             for cell in package.xml(sheet).iter(f'{S}c') if cell.get('t') == 's']
    used = {index: new for new, index in enumerate(sorted({int(cell.findtext(S + 'v')) for cell in cells}))}
    strings[:] = [strings[index] for index in used]
    strings.set('count', str(len(cells)))
    strings.set('uniqueCount', str(len(used)))
    for cell in cells:
        value = cell.find(S + 'v')
        value.text = str(used[int(value.text)])


def apply_template(template, donor_bytes):
    package, donor = template.package, Package(donor_bytes)
    styles = Styles(template, SimpleNamespace(package=donor))
    target_sheets = worksheets(package)
    book = package.xml(CORE)
    for name, (definition, donor_part) in worksheets(donor).items():
        previous = None
        if name in target_sheets:
            _, part = target_sheets[name]
            previous = package.xml(part)
        else:
            part = unused_part(package, donor_part)
            relation = add_relationship(rels(package, CORE), 'worksheet', relpath(part, dirname(CORE)))
            sheets = book.find(S + 'sheets')
            node = deepcopy(definition)
            node.set('sheetId', str(max(int(item.get('sheetId')) for item in sheets) + 1))
            node.set(REL_ID, relation)
            sheets.append(node)
        updated = deepcopy(donor.xml(donor_part))
        old_table_path = package.related(part, 'table') if previous is not None else None
        old_table = package.xml(old_table_path) if old_table_path else None
        keep_layout = previous is not None and name != REVIEW_META_SHEET
        if keep_layout:
            remove_saved_checkboxes(package, part, previous)
        mapped_cells(updated, previous if keep_layout and old_table is not None else None,
                     donor, styles, package.strings)
        if keep_layout and old_table is None:
            edited_cols = updated.find(S + 'cols')
            if edited_cols is not None:
                preserve_geometry(edited_cols, previous, {}, {})
            originals = {cell.get('r'): cell.get('s') for cell in previous.iter(S + 'c') if cell.get('s') is not None}
            for cell in updated.iter(S + 'c'):
                if cell.get('r') in originals:
                    cell.set('s', originals[cell.get('r')])
        replace_attachments(package, donor, part, donor_part, updated, old_table)
        if keep_layout:
            for section in list(previous):
                if section.tag in {S + name for name in REGENERATED}:
                    previous.remove(section)
            for section in list(updated):
                if section.tag in {S + name for name in REGENERATED}:
                    set_section(previous, section)
        elif previous is None:
            add_part(package, donor, donor_part, part, updated)
        else:
            package.documents[part] = updated

    update_print_areas(package, donor)
    activate_overview(package)
    if APP_PROPERTIES in package.parts:
        app = package.xml(APP_PROPERTIES)
        if (base := app.find(APP_NS + 'HyperlinkBase')) is not None:
            app.remove(base)
    calc = book.find(S + 'calcPr')
    if calc is None:
        calc = XML.SubElement(book, S + 'calcPr')
    calc.attrib.update({'calcMode': 'auto', 'fullCalcOnLoad': '1', 'forceFullCalc': '1'})
    for rel in list(rels(package, CORE)):
        if rel.get('Type', '').endswith('/calcChain'):
            remove_part(package, package.related(CORE, 'calcChain', rel.get('Id')))
            rel.getparent().remove(rel)
    compact_strings(package)
    return package.write()


def read_pages(data, selected=None, *, package=None):
    package = package if package is not None else Package(data)
    pages = {}
    with ZipFile(BytesIO(data)) as archive:
        strings = shared_strings(archive)
        for name, (node, part) in worksheets(package).items():
            if selected is not None and name not in selected:
                pages[name] = {'visible': node.get('state', 'visible') == 'visible'}
                continue
            sheet = package.xml(part)
            relationships = sheet_relationships(archive, part)
            links = {}
            for link in sheet.findall(f'{S}hyperlinks/{S}hyperlink'):
                ref = link.get('ref')
                relation = relationships[link.get(REL_ID)]
                require(ref not in links and not link.get('location') and relation.get('TargetMode') == 'External'
                        and relation['Type'] == ROLE + 'hyperlink', f'「{name}」{ref} 的文件链接无效')
                links[ref] = relation['Target']
            table = package.related(part, 'table')
            header_range = None
            if table is not None:
                table = package.xml(table)
                filter_range = table.find(S + 'autoFilter').get('ref')
                header_range = (table.get('name'), table.get('ref'), filter_range,
                                xml_key(table.find(S + 'tableColumns')))
                require(table.get('ref') == filter_range, f'「{name}」表格与筛选范围不一致')
            formulas = {cell.get('r'): cell.findtext(S + 'f') for cell in sheet.iter(S + 'c')
                        if cell.find(S + 'f') is not None}
            require(not any('#REF!' in formula or '[@[' in formula for formula in formulas.values())
                    and not any(cell.get('t') == 'e' for cell in sheet.iter(S + 'c')), f'「{name}」包含错误公式')
            validations = sheet.find(S + 'dataValidations')
            conditionals = deepcopy(sheet.findall(S + 'conditionalFormatting'))
            for condition in conditionals:
                for rule in condition:
                    if dxf := rule.attrib.pop('dxfId', None):
                        require(int(dxf) < len(package.xml('xl/styles.xml').find(S + 'dxfs')),
                                f'「{name}」条件格式样式无效')
            disabled_controls = set()
            drawing = sheet.find(S + 'legacyDrawing')
            if drawing is not None:
                vml = package.xml(package.related(part, 'vmlDrawing', drawing.get(REL_ID)))
                for control in vml.findall(f'.//{VML_EXCEL}ClientData[@ObjectType="Checkbox"]'):
                    disabled = control.findtext(VML_EXCEL + 'Disabled')
                    if disabled in ('', '1', 'True', 'true'):
                        column, _, row, *_ = map(int, control.findtext(VML_EXCEL + 'Anchor').split(','))
                        disabled_controls.add(xl_rowcol_to_cell(row, column))
            pages[name] = {
                'visible': node.get('state', 'visible') == 'visible', 'rows': workbook_rows(sheet, strings),
                'formulas': formulas, 'links': links, 'table': header_range,
                'notes': sheet_notes(archive, part, relationships, with_authors=True),
                'controls': checkbox_controls(archive, part, sheet, relationships),
                'disabled_controls': disabled_controls,
                'validations': xml_key(validations) if validations is not None else None,
                'conditions': [xml_key(condition) for condition in conditionals],
                'pane': sheet.find(f'{S}sheetViews/{S}sheetView/{S}pane'),
                'column_visibility': {index: node.get('hidden', '0') for index, node in column_styles(sheet).items()},
                'types': {cell.get('r'): 'text' if cell.get('t') in ('s', 'inlineStr') else cell.get('t', 'n')
                          for cell in sheet.iter(S + 'c')},
            }
    return pages


def verify_template(data, donor):
    expected_pages = read_pages(donor)
    package = Package(data)
    pages = read_pages(data, expected_pages, package=package)
    calc = package.xml(CORE).find(S + 'calcPr')
    require(calc is not None and calc.get('calcMode') == 'auto' and calc.get('fullCalcOnLoad') == '1',
            '输出工作簿没有启用自动重算')
    for name, expected in expected_pages.items():
        require(name in pages, f'输出缺少「{name}」工作表')
        actual = pages[name]
        for field, label in [('rows', '明细值及公式缓存'), ('formulas', '公式'), ('links', '超链接'),
                             ('table', '表格及筛选'), ('notes', 'Notes'), ('controls', '复选框'),
                             ('disabled_controls', '只读复选框'),
                             ('validations', '数据验证'), ('conditions', '条件格式'), ('visible', '可见性'),
                             ('column_visibility', '可见列和隐藏辅助列'),
                             ('types', '文本、数值与 Boolean 类型')]:
            require(actual[field] == expected[field], f'「{name}」的{label}与重算结果不符')
        if (pane := expected['pane']) is not None:
            require(actual['pane'] is not None and all(
                actual['pane'].get(axis, '0') == pane.get(axis, '0') for axis in ('xSplit', 'ySplit')),
                f'「{name}」冻结窗格无效')
    return pages
