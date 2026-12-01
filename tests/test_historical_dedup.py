from datetime import datetime
import json
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree as XML
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'wly-invoice-organization' / 'scripts'))
import historical_dedup as historical
from historical_template import APP_NS, APP_PROPERTIES, read_pages
from workbook import (BUSINESS_REVIEW_LAYOUT, BUYER, BUYER_LAYOUT, GROUP_NONE, INCLUDE, INVOICE_CHECKBOX,
                      REVIEW_LAYOUT, REVIEW_META_SHEET, SHEET_NAMES, canonical_data, render_workbook)
from workbook_history import Package
from workspace import FULL, OUTPUT, WORKBOOK


def run_cli(*args):
    result = subprocess.run([sys.executable, '-B', '-X', 'utf8', historical.__file__, *map(str, args)],
                            capture_output=True, encoding='utf-8', check=False)
    return result.returncode, json.loads(result.stdout)


def fixture(root, task, invoices, *, version=BUYER_LAYOUT):
    source = root / task / FULL
    source.mkdir(parents=True)
    workbook = root / task / OUTPUT / WORKBOOK
    workbook.parent.mkdir()
    entries, groups = [], {}
    for index, (number, total, include, group) in enumerate(invoices, 1):
        identifier = f'SRC-{index:03}'
        name = '替票 发票 #%.pdf' if index == 1 else '发票.pdf'
        path = f'证据文件/发票/{identifier}/{name}'
        evidence = workbook.parent / path
        evidence.parent.mkdir(parents=True)
        evidence.write_bytes(b'%PDF synthetic test')
        entry = {
            'id': identifier, 'kind': 'invoice', 'path': name, 'issues': [], 'evidence': path,
            'number': number, 'items': [f'{task}项目{index}'], 'amount': total, 'buyer': task,
            'batch_number': 1, 'record_duplicates': {'1': {'group': group, 'include': include}},
        }
        if index == 1:
            entry['edits'] = {'1': {'review': '修改后确认', 'notes': {
                '发票号码': {'text': '人工核对\n保留前导零', 'author': '复核员'}},
                'values': {'备注': '保留人工备注', '业务类型': '商品采购'},
                'baselines': {'备注': None, '业务类型': '待判断'}}}
        if total is None and version >= BUYER_LAYOUT:
            entry['edits'] = {'1': {'review': '核对完成（存在无法确定项）', 'unknown': ['total']}}
        entries.append(entry)
        if group:
            groups.setdefault(group, []).append(identifier.replace('SRC', 'INV'))
    entries.extend([
        {'id': 'SRC-901', 'kind': 'screenshot', 'path': '截图.png', 'platform': '示例', 'issues': [],
         'orders': [{'merchant': '店铺', 'products': ['订单'], 'amount': 100}], 'edits': {}},
        {'id': 'SRC-902', 'kind': 'nonstandard', 'path': '图片.png', 'platform': '示例', 'issues': [],
         'first_record': 1, 'orders': [{'merchant': '店铺', 'products': ['业务'], 'amount': 70}]},
        {'id': 'SRC-903', 'kind': 'unclassified', 'path': '待分类.png', 'issues': ['测试'], 'ext': '.png'},
    ])
    result = {'layout_version': version, 'input': str(source), 'files': entries, 'groups': [],
              'record_groups': [{'id': group, 'kind': 'invoice', 'record_count': len(members),
                                 'members': members, 'conflict_reasons': []} for group, members in groups.items()]}
    if version < BUYER_LAYOUT - 1:
        for entry in entries:
            entry.pop('record_duplicates', None)
    workbook.write_bytes(render_workbook(canonical_data(result), workbook.parent))
    return workbook


def edit_workbook(path, fn):
    book = Package(path.read_bytes())
    fn(book)
    path.write_bytes(book.write())


def set_inline(cell, value):
    cell[:] = []
    cell.set('t', 'inlineStr')
    XML.SubElement(XML.SubElement(cell, historical.S + 'is'), historical.S + 't').text = value


class HistoricalDedupTest(unittest.TestCase):
    def setUp(self):
        self.temporary = TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name).resolve() / '工作区'
        self.root.mkdir()

    def generate(self, paths, base, *, root=None, now=None):
        return historical.generate(paths, base, historical.confirmation(paths), root, now=now)

    def test_routes_and_confirmation(self):
        first = fixture(self.root, 'A', [('0008', 1, True, None)])
        second = fixture(self.root, 'B', [('0009', 2, True, None)])
        third = fixture(self.root, 'C', [('0010', 3, True, None)])
        invalid = self.root / '损坏' / OUTPUT / WORKBOOK
        invalid.parent.mkdir(parents=True)
        invalid.write_bytes(b'bad zip')
        for name in ('版本备份', '历史去重结果', '增量补录', '原始材料', '.发票运行'):
            ignored = self.root / name / OUTPUT / WORKBOOK
            ignored.parent.mkdir(parents=True)
            shutil.copyfile(first, ignored)
        for name in ('~$完成表.xlsx', '本次补录.xlsx', '其他.xlsx'):
            shutil.copyfile(first, first.parent / name)
        archived = first.parent / '版本备份' / WORKBOOK
        archived.parent.mkdir()
        shutil.copyfile(first, archived)
        code, identified = run_cli('identify', first)
        self.assertEqual((code, identified['status']), (0, 'ask_historical_dedup'))
        self.assertFalse((self.root / historical.OUTPUT / '待验证.xlsx').exists())
        with patch('historical_dedup.scanned_paths', side_effect=AssertionError('multi-input must not scan')):
            direct = historical.candidates([third, first])
        self.assertEqual([row['path'] for row in direct['candidates']], [str(third), str(first)])
        code, scan = run_cli('candidates', second, '--scan')
        self.assertEqual(code, 0)
        self.assertEqual([row['path'] for row in scan['candidates']], list(map(str, (second, first, third))))
        self.assertEqual([row['path'] for row in scan['rejected']], [str(invalid)])
        edited = historical.candidates([third, second])
        self.assertNotEqual(scan['confirmation'], edited['confirmation'])
        code, result = run_cli('generate', second, third, '--confirmed', edited['confirmation'], '--base', second)
        self.assertEqual(code, 1)
        self.assertIn('重新展示并确认', result['reason'])
        self.assertRaisesRegex(ValueError, '同一绝对路径', historical.candidates, [third, third])
        detached = self.root / '外部完成表.xlsx'
        shutil.copyfile(first, detached)
        self.assertEqual(run_cli('candidates', detached, '--scan')[1]['status'], 'requires_workspace_root')
        manual = run_cli('candidates', detached, '--scan', '--workspace-root', self.root)[1]
        self.assertEqual(manual['candidates'][0]['path'], str(detached))
        scan_from_backup = historical.candidates([archived], scan=True, explicit_root=self.root)
        self.assertEqual([item['path'] for item in scan_from_backup['rejected']], [str(archived), str(invalid)])
        multi = historical.candidates([first, detached])
        self.assertIsNone(multi['workspace_root'])
        self.assertEqual(self.generate([first, detached], first)['status'], 'requires_workspace_root')

    def test_merge_preserves_template_provenance_controls_and_stats(self):
        a = fixture(self.root, '甲', [
            ('0007', 100, False, 'DUP-001'), ('0007', 12, True, 'DUP-001'),
            ('all-none', 250, False, 'DUP-002'), ('all-none', 300, False, 'DUP-002'),
            ('7', 5, False, None), ('   ', 4, True, None), (None, None, True, None),
        ])
        b = fixture(self.root, '乙', [('0007', 17, True, None), ('only-choice', 22, True, None)])
        c = fixture(self.root, '丙', [('only-choice', 9, False, None), ('0007 ', 20, True, None)])
        external = self.temporary.name
        absolute = Path(external) / '外部 发票 #%.png'
        Image.new('RGB', (24, 24), 'navy').save(absolute)

        def customize(book):
            page = book.xml('xl/worksheets/sheet3.xml')
            page.find(f'{historical.S}cols/{historical.S}col[@min="3"]').set('width', '30.25')
            workbook = book.xml(historical.CORE)
            names = workbook.find(historical.S + 'definedNames')
            XML.SubElement(names, historical.S + 'definedName', name='InvoiceTitle').text = "'统计总览'!$A$2"
            sheet = 'xl/worksheets/sheet3.xml'
            next(rel for rel in book.relationships(sheet) if rel.get('Type').endswith('/hyperlink')).set(
                'Target', absolute.as_uri())
        edit_workbook(a, customize)
        missing = c.parent / '证据文件/发票/SRC-002/发票.pdf'
        missing.unlink()
        before = {source: source.read_bytes() for source in (a, b, c)}
        moment = datetime(2026, 11, 30, 16, 30)
        result = self.generate([b, c, a], a, now=moment)
        self.assertEqual(result['status'], 'published', result)
        self.assertEqual(result['sources'], [{'path': str(path), 'rows': count} for path, count in ((a, 7), (b, 2), (c, 2))])
        self.assertEqual((result['invoice_rows'], result['duplicate_groups'], result['duplicate_rows'],
                          result['included_rows'], result['blank_numbers']), (11, 3, 7, 5, 2))
        self.assertEqual(result['included_amount'], '58.0')
        self.assertEqual(result['evidence_links_verified'], 10)
        self.assertEqual(result['evidence_unavailable'][0]['row'], 3)
        self.assertEqual(result['source_links_verified'], 3)
        self.assertEqual(result['default_inclusion'], [])
        output = Path(result['output'])
        self.assertEqual(output.name, '历史发票汇总_20261130_163000.xlsx')
        pages = read_pages(output.read_bytes())
        self.assertEqual(tuple(name for name, sheet in pages.items() if sheet['visible']),
                         (*SHEET_NAMES, '汇总来源'))
        for name in (SHEET_NAMES[1], SHEET_NAMES[3], SHEET_NAMES[4]):
            self.assertEqual(set(pages[name]['rows']), {'1', '2'})
            self.assertFalse(any(value not in (None, '0') for value in pages[name]['rows']['2'].values()))
            self.assertTrue(pages[name]['table'])
        detail = pages[SHEET_NAMES[2]]
        table = detail['table'][1]
        self.assertTrue(table.endswith('12'))
        cols = {value: column for column, value in detail['rows']['1'].items() if value}
        field = lambda row, name: detail['rows'][str(row)].get(cols[name])
        self.assertEqual([field(row, '是否计入') for row in (2, 3, 4, 5, 6, 9, 10, 11)],
                         ['0', '1', '0', '0', '0', '0', '1', '0'])
        self.assertEqual([field(row, '发票号码') for row in (2, 6, 7, 8, 12)], ['0007', '7', '   ', None, '0007 '])
        self.assertEqual([field(row, '来源工作簿编号') for row in (2, 9, 11)], ['XLSX-001', 'XLSX-002', 'XLSX-003'])
        provenance = pages['汇总来源']['rows']
        self.assertEqual(provenance['1']['A'], '来源工作簿编号')
        self.assertEqual([provenance[str(row)]['A'] for row in (2, 3, 4)], ['XLSX-001', 'XLSX-002', 'XLSX-003'])
        self.assertIn('SRC-002', detail['links'][cols['源文件'] + '3'])
        self.assertEqual([field(row, '原始行号') for row in (2, 5, 9, 11)], ['2', '5', '2', '2'])
        self.assertEqual(field(2, BUYER), '甲')
        self.assertEqual(field(2, '备注'), '保留人工备注')
        self.assertEqual(field(2, '业务类型'), '商品采购')
        self.assertEqual(field(2, '人工审核情况'), '修改后确认')
        self.assertEqual(field(2, INVOICE_CHECKBOX), '1')
        self.assertEqual(detail['notes'][cols['发票号码'] + '2']['author'], '复核员')
        self.assertIn('A2', detail['disabled_controls'])
        self.assertNotIn('A6', detail['disabled_controls'])
        self.assertIn('A6', detail['controls'])
        self.assertEqual(detail['formulas'][detail['controls']['A2']], "'统计总览'!$B$42=\"INV-001\"")
        self.assertNotIn(detail['controls']['A6'], detail['formulas'])
        self.assertIn(cols[INVOICE_CHECKBOX] + '2', detail['controls'])
        self.assertEqual(pages[REVIEW_META_SHEET]['rows']['3']['B'], 'INV-007')
        self.assertFalse(pages[REVIEW_META_SHEET]['visible'])
        self.assertEqual(pages[SHEET_NAMES[0]]['rows']['43']['B'], GROUP_NONE)
        package = Package(output.read_bytes())
        invoice_part = package.related(historical.CORE, 'worksheet', 'rId3')
        self.assertEqual(package.xml(invoice_part).find(
            f'{historical.S}cols/{historical.S}col[@min="3"]').get('width'), '30.25')
        self.assertIsNotNone(package.xml(historical.CORE).find(
            f'{historical.S}definedNames/{historical.S}definedName[@name="InvoiceTitle"]'))
        retry = self.generate([b, c, a], b, now=moment)
        self.assertEqual(retry['status'], 'published', retry)
        self.assertTrue(retry['output'].endswith('_2.xlsx'))
        self.assertEqual(retry['sources'][0]['path'], str(b))
        self.assertEqual(retry['included_amount'], '63.0')
        self.assertEqual(before, {source: source.read_bytes() for source in before})
        self.assertEqual(len(historical.candidates([a], scan=True)['candidates']), 3)

    def test_legacy_layout_unknown_selection_and_original_sparse_row(self):
        old = fixture(self.root, '旧', [('001', 4, True, None), ('001', 9, True, None)],
                      version=BUSINESS_REVIEW_LAYOUT)
        current = fixture(self.root, '新', [('001', 16, False, None)])
        supported = self.generate([current, old], old)
        self.assertEqual(supported['status'], 'published', supported)
        pages = read_pages(Path(supported['output']).read_bytes())
        detail = pages[SHEET_NAMES[2]]
        self.assertNotIn(BUYER, detail['rows']['1'].values())
        self.assertEqual([detail['rows'][str(row)]['A'] for row in (2, 3, 4)], ['1', '0', '0'])
        self.assertEqual(detail['disabled_controls'], {'A2', 'A3', 'A4'})
        self.assertIn('InvoiceRows[计入统计值]', pages[SHEET_NAMES[0]]['formulas']['R13'])

        def remove_controls_and_move_row(book):
            path = 'xl/worksheets/sheet3.xml'
            doc = book.xml(path)
            storage = next(column for column, field in read_pages(old.read_bytes())[SHEET_NAMES[2]]['rows']['1'].items()
                           if field == '是否计入控件值')
            rows = doc.find(historical.S + 'sheetData')
            for row in list(rows)[1:]:
                for cell in list(row):
                    if historical.col(cell.get('r')) in ('A', storage):
                        row.remove(cell)
            last = rows[-1]
            last.set('r', '9')
            for cell in last:
                cell.set('r', historical.col(cell.get('r')) + '9')
        edit_workbook(old, remove_controls_and_move_row)
        result = self.generate([old, current], current)
        self.assertEqual(result['status'], 'published', result)
        self.assertEqual(result['default_inclusion'], [{'group': 'DUP-001', 'number': '001',
                                                        'path': str(current), 'row': 2}])
        sheet = read_pages(Path(result['output']).read_bytes())[SHEET_NAMES[2]]['rows']
        cols = {header: key for key, header in sheet['1'].items() if header}
        self.assertEqual(sheet['4'][cols['原始行号']], '9')
        self.assertIsNone(sheet['3'][cols[BUYER]])
        self.assertEqual(result['included_amount'], '16.0')

    def test_bad_input_or_verification_failure_never_publishes(self):
        base = fixture(self.root, 'A', [('001', 3, True, None)])
        second = fixture(self.root, 'B', [('002', 4, True, None)])
        candidates = historical.candidates([base, second])
        second.unlink()
        code, moved = run_cli('generate', base, second, '--base', base, '--confirmed', candidates['confirmation'])
        self.assertEqual(code, 1)
        self.assertEqual(moved['stage'], '读取来源')
        self.assertIn(str(second), moved['reason'])
        for missing in ('标准发票明细', '价税合计（小写）'):
            broken = self.root / (missing + '.xlsx')
            shutil.copyfile(base, broken)
            def break_structure(book):
                if missing == '标准发票明细':
                    book.xml(historical.CORE).find(f'.//{historical.S}sheet[@name="{missing}"]').set('name', '其他')
                else:
                    set_inline(book.xml('xl/worksheets/sheet3.xml').find(f'.//{historical.S}c[@r="F1"]'), '金额栏')
            edit_workbook(broken, break_structure)
            code, failure = run_cli('identify', broken)
            self.assertEqual(code, 1)
            self.assertIn(missing, failure['reason'])
            self.assertIn(str(broken), failure['reason'])
        with patch('historical_dedup.verify_output', side_effect=ValueError('模拟控件损坏')):
            failed = self.generate([base], base)
        self.assertEqual(failed['stage'], '验证工作簿')
        self.assertEqual(failed['published'], False)
        self.assertEqual(list((self.root / historical.OUTPUT).iterdir()), [])
        with patch('historical_dedup.file_stamp', side_effect=[(1,), (2,)]):
            changed = self.generate([base], base)
        self.assertIn('生成期间已变更', changed['reason'])
        self.assertEqual(list((self.root / historical.OUTPUT).iterdir()), [])
        def break_source_link(path, output, root):
            if path == base:
                return '../irrecoverable.xlsx'
            return saved_link(path, output, root)
        saved_link = historical.output_link
        with patch('historical_dedup.output_link', side_effect=break_source_link):
            missing_link = self.generate([base], base)
        self.assertEqual(missing_link['stage'], '验证工作簿')
        self.assertEqual(list((self.root / historical.OUTPUT).iterdir()), [])
        verified = self.generate([base], base)
        self.assertEqual(verified['status'], 'published', verified)

    def test_saved_group_choice_overrides_stale_cache_and_order_resolves_conflicts(self):
        first = fixture(self.root, '甲', [('0007', 10, True, 'DUP-001'), ('0007', 11, False, 'DUP-001'),
                                         ('选择顺序', 20, True, None)])
        second = fixture(self.root, '乙', [('0007', 12, False, None), ('选择顺序', 21, True, None)])
        base = fixture(self.root, '丙', [('选择顺序', 22, False, None)])

        def change_selection(book):
            summary = book.xml('xl/worksheets/sheet1.xml')
            cell = summary.find(f'.//{historical.S}c[@r="B42"]')
            set_inline(cell, 'INV-002')
        edit_workbook(first, change_selection)
        result = self.generate([second, first, base], base)
        self.assertEqual(result['status'], 'published', result)
        self.assertEqual(result['included_amount'], '32.0')
        pages = read_pages(Path(result['output']).read_bytes())
        summary = pages[SHEET_NAMES[0]]['rows']
        self.assertEqual((summary['42']['B'], summary['43']['B']), ('INV-003', 'INV-005'))

    def test_empty_base_and_invalid_base_do_not_silently_change_template(self):
        empty = fixture(self.root, '空表', [])
        result = self.generate([empty], empty)
        self.assertEqual(result['status'], 'published', result)
        self.assertEqual((result['invoice_rows'], result['included_amount']), (0, '0'))
        invalid = fixture(self.root, '不支持模板', [('0007', 1, True, None)])

        def remove_totals(book):
            sheet = book.xml('xl/worksheets/sheet1.xml')
            cell = sheet.find(f'.//{historical.S}c[@r="A10"]')
            cell.remove(cell.find(historical.S + 'f'))
        edit_workbook(invalid, remove_totals)
        self.assertEqual(historical.candidates([empty, invalid])['rejected'], [])
        failed = self.generate([empty, invalid], invalid)
        self.assertEqual(failed['stage'], '核验基准模板')
        self.assertIn('重新选择基准工作簿', failed['reason'])
        self.assertIn(str(invalid), failed['reason'])

    def test_four_sheet_legacy_source_and_unread_other_business_sheet(self):
        old = fixture(self.root, '旧式四表', [('0002', 13, True, None)], version=REVIEW_LAYOUT)
        base = fixture(self.root, '基准五表', [('0002', 17, False, None)])
        part_reads = []
        def track_reads(archive, name, *args, **kwargs):
            part_reads.append(name)
            return ZipFile.read(archive, name, *args, **kwargs)

        class TrackedZip(ZipFile):
            read = track_reads

        with patch('historical_dedup.ZipFile', TrackedZip):
            result = self.generate([old, base], base)
        self.assertEqual(result['status'], 'published', result)
        self.assertNotIn('xl/worksheets/sheet2.xml', part_reads)
        self.assertNotIn('xl/worksheets/sheet4.xml', part_reads)
        self.assertNotIn('xl/worksheets/sheet5.xml', part_reads)
        self.assertEqual(result['included_amount'], '13.0')
        pages = read_pages(Path(result['output']).read_bytes())
        rows = pages[SHEET_NAMES[2]]['rows']
        cols = {name: key for key, name in rows['1'].items() if name}
        self.assertEqual(rows['3'][cols['发票号码']], '0002')
        self.assertIsNone(rows['3'][cols[BUYER]])
        self.assertEqual(rows['3'][cols['来源工作簿编号']], 'XLSX-002')

    def test_saved_hyperlink_base_is_applied_to_source_and_rejected_for_new_relative_links(self):
        source = fixture(self.root, 'A', [('001', 2, True, None)])
        outside = Path(self.temporary.name) / '独立证据根'
        outside.mkdir()
        shutil.move(source.parent / '证据文件', outside)

        def set_hyperlink_base(book):
            app = book.xml(APP_PROPERTIES)
            XML.SubElement(app, APP_NS + 'HyperlinkBase').text = outside.as_uri()
        edit_workbook(source, set_hyperlink_base)
        result = self.generate([source], source)
        self.assertEqual(result['status'], 'published', result)
        self.assertEqual(result['evidence_links_verified'], 1)
        package = Package(Path(result['output']).read_bytes())
        self.assertIsNone(package.xml(APP_PROPERTIES).find(APP_NS + 'HyperlinkBase'))


if __name__ == '__main__':
    unittest.main()
