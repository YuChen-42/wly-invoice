from argparse import Namespace
from base64 import b64decode
from io import BytesIO
import json
from pathlib import Path
import os
import re
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from xml.etree import ElementTree
from zipfile import ZipFile

SCRIPTS = Path(__file__).resolve().parents[1] / 'wly-invoice-organization' / 'scripts'
sys.path.insert(0, str(SCRIPTS))

from business import BUSINESS_TYPES
from invoice import (MAIN_NS, checkbox_controls, digest, finish, prepare, preview,
                     publish_directory, read_json, save_json, scan, sheet_notes, sheet_relationships, verify)
import xlsxwriter

from workbook import (FILE_METRICS, detail_sheet, file_counts, formats,
                      invoice_headers, link, screenshot_headers, source_key, unclassified_sheet)

class InvoiceWorkflowTest(unittest.TestCase):
    def setUp(self):
        temporary = TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name).resolve()
        self.source = self.root / 'input'
        self.source.mkdir()
        self.input_bytes = {
            'a.png': b'identical screenshots of two orders',
            'b.png': b'identical screenshots of two orders',
            'c.png': b'identical screenshots with conflicting extraction',
            'd.png': b'identical screenshots with conflicting extraction',
            'e.png': b'cannot determine order boundaries',
            'a/duplicate #1.pdf': b'standard invoice content A',
            'b/duplicate #1.pdf': b'standard invoice content B',
            'c.pdf': b'standard invoice conflict A',
            'd.pdf': b'standard invoice conflict B',
            'unsupported.txt': b'file outside accepted formats',
        }
        for name, data in self.input_bytes.items():
            file = self.source / name
            file.parent.mkdir(parents=True, exist_ok=True)
            file.write_bytes(data)

    def prepare_preview(self, name, output_parent=None, *, review_compatible=False):
        run = self.root / name
        manifest = scan(Namespace(input=self.source, run=run,
                                  output_parent=output_parent or self.root / f'output-{name}'))
        classifications = {}
        parsed = {}
        for file in manifest['files']:
            if not file['candidate']:
                continue
            path = file['path']
            identifier = file['id']
            kind = 'screenshot' if path.endswith('.png') else 'invoice'
            classifications[identifier] = {'kind': kind}
            if path in ('a.png', 'b.png'):
                parsed[identifier] = {'platform': '演示平台', 'orders': [
                    {'amount': '0.00', 'boundary': '20-50'},
                    {'amount': None, 'boundary': '55-88', 'reason': '待核对演示金额'},
                ]}
            elif path in ('c.png', 'd.png'):
                parsed[identifier] = {'platform': '演示平台', 'orders': [
                    {'amount': '1.00' if path == 'c.png' else '2.00', 'boundary': '20-50'},
                ]}
            elif path == 'e.png':
                parsed[identifier] = {'platform': None, 'orders': None}
            else:
                parsed[identifier] = {
                    'number': '00001' if '/' in path else '00002',
                    'items': ['项目甲', '项目丙' if path == 'd.pdf' else '项目乙'],
                    'amount': '7.25',
                }
        save_json(run / 'class.json', classifications)
        save_json(run / 'parsed.json', parsed)
        prepare(Namespace(run=run, classification=run / 'class.json'))
        initial = preview(Namespace(run=run, parsed=run / 'parsed.json', review_compatible=review_compatible))
        self.assertEqual(len(initial['duplicate_groups']), 4)
        self.assertEqual(sum(bool(group['conflict_reasons'])
                             for group in initial['duplicate_groups']), 2)
        self.assertEqual(initial['source_count'], 10)
        summary = self.sheet_values(initial['workbook'], 1)
        self.assertEqual([summary[cell] for cell in ('H13', 'F28', 'R13')], ['6', '2', '4'])
        return run

    def assert_originals_unchanged(self):
        for name, data in self.input_bytes.items():
            self.assertEqual((self.source / name).read_bytes(), data)

    def test_default_output_stays_in_working_directory(self):
        run = self.root / '.state' / 'scan'
        subprocess.run([sys.executable, '-B', str(SCRIPTS / 'invoice.py'), 'scan',
                        str(self.source), '--run', str(run)],
                       cwd=self.root, capture_output=True, check=True)
        manifest = read_json(run / 'manifest.json')
        self.assertEqual(Path(manifest['output']), self.root / 'output' / 'scan' / '发票整理结果')

    def test_all_duplicate_rows_and_evidence_remain_after_finish(self):
        run = self.prepare_preview('keep', review_compatible=True)
        state = read_json(run / 'result.json')
        path = Path(state['output']) / '发票汇总.xlsx'
        old = path.read_bytes()
        workbench = path.parent / '审核工作台'
        template = SCRIPTS.parent / 'assets' / 'review-workbench'
        self.assertEqual(
            {file.relative_to(workbench): file.read_bytes() for file in workbench.rglob('*')
             if file.is_file() and file.name != '发票审核.html'},
            {file.relative_to(template): file.read_bytes() for file in template.rglob('*') if file.is_file()},
        )
        html = (workbench / '发票审核.html').read_text(encoding='utf-8')
        embedded = re.search(r'<script id="preloaded-xlsx"[^>]*>([^<]+)</script>', html)[1]
        self.assertEqual(b64decode(embedded, validate=True), old)
        data = json.loads(re.search(r'<script id="preloaded-review"[^>]*>([^<]+)</script>', html)[1])
        self.assertEqual(data['datasetId'], digest(path))
        first = data['records'][0]
        self.assertEqual(first['key'], 'screenshot:IMG-002-01')
        self.assertEqual(first['values']['paid'], 0)
        self.assertEqual(first['original'], first['values'])
        self.assertEqual(first['excel'], {'sheet': '截图订单明细', 'row': 2,
                                          'cells': {'merchant': 'B2', 'products': 'C2', 'paid': 'H2',
                                                    'status': 'N2', 'id': 'D2'}})
        self.assertEqual(data['sources'][first['sourceId']]['pages'], ['evidence/图片截图/演示平台_001.png'])
        self.assertIn('PDF 页面转换失败', data['sources'][data['records'][-1]['sourceId']]['error'])
        result = finish(Namespace(run=run))
        self.assertEqual(verify(Namespace(run=run)), result)
        self.assertEqual(finish(Namespace(run=run)), result)
        self.assertEqual(result['review_workbench'], (workbench / '发票审核.html').as_uri())
        self.assertEqual(result['review_workbench_import'], (workbench / 'index.html').as_uri())
        self.assertEqual(path.read_bytes(), old)
        self.assertEqual((result['screenshot_rows'], result['invoice_rows']), (7, 4))
        self.assertEqual([result[name] for name in ('duplicate_screenshot_groups', 'duplicate_screenshot_records',
                                                    'duplicate_invoice_groups', 'duplicate_invoice_records',
                                                    'conflict_groups')], [2, 6, 2, 4, 2])
        for file in result['files']:
            if file['kind']:
                self.assertEqual((path.parent / file['evidence']).read_bytes(), self.input_bytes[file['source']])
        self.assertNotIn('representative', str(state))
        with ZipFile(path) as workbook:
            self.assertIn(r'evidence\图片截图\演示平台_001.png',
                          workbook.read('xl/worksheets/_rels/sheet2.xml.rels').decode())
            self.assertIn('duplicate%20%231.pdf', workbook.read('xl/worksheets/_rels/sheet3.xml.rels').decode())
        self.assert_originals_unchanged()

    def test_finish_bundles_workbench_for_existing_review_workbook(self):
        with patch('invoice.bundle_review_workbench'):
            run = self.prepare_preview('existing', review_compatible=True)
            existing = finish(Namespace(run=run))
        workbook = Path(existing['workbook'])
        original = workbook.read_bytes()
        workbench = workbook.parent / '审核工作台'
        self.assertNotIn('review_workbench', verify(Namespace(run=run)))
        self.assertFalse(workbench.exists())

        result = finish(Namespace(run=run))
        self.assertEqual(result['review_workbench'], (workbench / 'index.html').as_uri())
        self.assertTrue((workbench / 'assets/vendor/pdf-worker-source.js').is_file())
        self.assertEqual(verify(Namespace(run=run)), result)
        self.assertEqual(workbook.read_bytes(), original)

    def test_v1_1_layout_preserves_workbook_and_validates_five_review_options(self):
        from workbook import REVIEW_LAYOUT

        with patch('workbook.REVIEW_V1_2_LAYOUT', REVIEW_LAYOUT):
            run = self.prepare_preview('v1-1', review_compatible=True)
        workbook = Path(read_json(run / 'result.json')['output']) / '发票汇总.xlsx'
        original = workbook.read_bytes()
        final = finish(Namespace(run=run))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertIn('review_workbench', final)
        self.assertEqual(workbook.read_bytes(), original)

    def test_publication_recovers_from_transient_windows_lock(self):
        staged, target = self.root / 'staged', self.root / 'published'
        staged.mkdir()
        (staged / 'file.txt').write_text('preserved', encoding='utf-8')
        locked = PermissionError('temporary file lock')
        locked.winerror = 5
        rename = type(staged).rename
        with patch.object(type(staged), 'rename') as mocked, patch('invoice.sleep'):
            def rename_after_lock(destination):
                if mocked.call_count == 1:
                    raise locked
                return rename(staged, destination)

            mocked.side_effect = rename_after_lock
            publish_directory(staged, target)
            self.assertEqual(mocked.call_count, 2)
        self.assertEqual((target / 'file.txt').read_text(encoding='utf-8'), 'preserved')

    def test_missing_duplicate_evidence_blocks_finish_without_touching_other_copies(self):
        run = self.prepare_preview('missing')
        result = read_json(run / 'result.json')
        entry = next(item for item in result['files'] if item['path'] == 'a.png')
        root = Path(result['output'])
        (root / entry['evidence']).unlink()
        with self.assertRaisesRegex(ValueError, '证据文件'):
            finish(Namespace(run=run))
        self.assertEqual(read_json(run / 'result.json')['phase'], 'preview')
        other = next(item for item in result['files'] if item['path'] == 'b.png')
        self.assertTrue((root / other['evidence']).is_file())
        self.assert_originals_unchanged()

    def prepare_mixed(self, files, kinds, parsed, batch='mixed'):
        source = self.root / f'{batch}-input'
        source.mkdir()
        for name, data in files.items():
            path = source / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(data)
        run = self.root / f'{batch}-run'
        manifest = scan(Namespace(input=source, run=run, output_parent=self.root / f'{batch}-output'))
        ids = {entry['path']: entry['id'] for entry in manifest['files']}
        save_json(run / 'classification.json', {ids[name]: {'kind': kind}
                                                 for name, kind in kinds.items()})
        prepared = prepare(Namespace(run=run, classification=run / 'classification.json'))
        save_json(run / 'parsed.json', {ids[name]: record for name, record in parsed.items()})
        return run, source, prepared

    def sheet_values(self, path, sheet_number):
        ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
        with ZipFile(path) as archive:
            strings = [node.findtext(f'{ns}t') for node in
                       ElementTree.fromstring(archive.read('xl/sharedStrings.xml'))]
            sheet = ElementTree.fromstring(archive.read(f'xl/worksheets/sheet{sheet_number}.xml'))
        values = {}
        for cell in sheet.findall(f'.//{ns}c'):
            value = cell.findtext(f'{ns}v')
            values[cell.get('r')] = strings[int(value)] if cell.get('t') == 's' else value
        return values

    def form_controls(self, archive, number):
        sheet = f'xl/worksheets/sheet{number}.xml'
        doc = ElementTree.fromstring(archive.read(sheet))
        return checkbox_controls(archive, sheet, doc, sheet_relationships(archive, sheet))

    def test_screenshot_rows_follow_orders_and_share_evidence(self):
        name = 'same-shop.png'
        # Synthetic Agent input: two cards from one shop, with two products in the first card.
        content = (b'shop A: card 1 completed, products A and B, order summary 38.50 / 2 items; '
                   b'shop A: card 2 with product C and no amount')
        run, source, _ = self.prepare_mixed({name: content}, {name: 'screenshot'}, {
            name: {'platform': '演示平台', 'orders': [
                {'amount': '38.50', 'boundary': '20-150',
                 'merchant': ' 示例店铺 ', 'products': ['文件夹', None, '笔记本']},
                {'amount': None, 'boundary': '155-245', 'reason': '订单卡片未显示金额',
                 'merchant': None, 'products': {'unknown': True}},
            ]},
        })
        preview(Namespace(run=run, parsed=run / 'parsed.json'))
        final = finish(Namespace(run=run))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertEqual(final['screenshot_rows'], 2)
        self.assertEqual(self.sheet_values(final['workbook'], 1)['H13'], '2')
        self.assertEqual(self.sheet_values(final['workbook'], 1)['F28'], '1')
        rows = self.sheet_values(final['workbook'], 2)
        self.assertNotEqual(rows['E2'], rows['E3'])
        self.assertEqual(rows['F2'], rows['F3'])
        self.assertEqual((rows['H2'], rows['H3']), ('正常', '正常'))
        self.assertEqual((rows['I2'], rows['J2']), ('38.5', '识别正常'))
        self.assertEqual((rows.get('I3'), rows['J3']), (None, '待人工核实'))
        self.assertEqual(rows['N2'], rows['N3'])
        self.assertEqual((rows['B1'], rows['C1']), ('店铺名称', '商品名称'))
        self.assertEqual((rows['B2'], rows['C2']), ('示例店铺', '文件夹\n笔记本'))
        self.assertEqual((rows.get('B3'), rows.get('C3')), (None, None))
        with ZipFile(final['workbook']) as workbook:
            sheet = workbook.read('xl/worksheets/sheet2.xml')
            self.assertIn(b'NOT(EXACT($G2,$S2))', sheet)
            self.assertIn(b'ISNUMBER($I2)', sheet)
            self.assertIn(b'ISNUMBER($T2)', sheet)
            self.assertIn(b'<hyperlink ref="N2"', sheet)
        root = Path(final['workbook']).parent
        evidence = root / final['files'][0]['evidence']
        self.assertEqual(list(evidence.parent.iterdir()), [evidence])
        self.assertEqual(evidence.read_bytes(), content)
        self.assertEqual((source / name).read_bytes(), content)

    def test_uncertain_platform_and_boundaries_keep_source_rows(self):
        files = {'partial.png': b'unbranded page with one card and incomplete region',
                 'unreadable.png': b'branded page with unreadable order separators'}
        run, _, _ = self.prepare_mixed(files, dict.fromkeys(files, 'screenshot'), {
            'partial.png': {'platform': None, 'orders': [{'amount': '8.00', 'boundary': '20-90'}, None]},
            'unreadable.png': {'platform': '演示平台', 'orders': None},
        })
        preview(Namespace(run=run, parsed=run / 'parsed.json'))
        final = finish(Namespace(run=run))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertEqual(final['screenshot_rows'], 3)
        self.assertEqual(self.sheet_values(final['workbook'], 1)['H13'], '1')
        self.assertEqual(final['parse_failed_screenshots'], 0)
        rows = self.sheet_values(final['workbook'], 2)
        self.assertEqual((rows['G2'], rows['H2'], rows['I2']), ('待识别平台', '正常', '8'))
        self.assertEqual(rows['F2'], rows['F3'])
        self.assertEqual(rows['N2'], rows['N3'])
        self.assertEqual(rows['G4'], '演示平台')
        for row in (3, 4):
            self.assertEqual(rows[f'H{row}'], '待人工拆分')
            self.assertIsNone(rows.get(f'I{row}'))
            self.assertEqual(rows[f'J{row}'], '不适用')
            self.assertEqual(rows[f'A{row}'], '1')
            self.assertEqual((rows.get(f'B{row}'), rows.get(f'C{row}')), (None, None))
        root = Path(final['workbook']).parent
        for item in final['files']:
            self.assertEqual((root / item['evidence']).read_bytes(), files[item['source']])

    def test_partial_screenshot_duplicate_keeps_platform_and_marks_conflict(self):
        files = dict.fromkeys(('first.png', 'second.png'), b'identical partial screenshots')
        record = {'platform': '演示平台', 'orders': [{'amount': '5.00', 'boundary': '20-90'}, None]}
        run, source, _ = self.prepare_mixed(files, dict.fromkeys(files, 'screenshot'),
                                            dict.fromkeys(files, record))
        preview(Namespace(run=run, parsed=run / 'parsed.json'))
        final = finish(Namespace(run=run))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertEqual(final['parse_failed_screenshots'], 0)
        self.assertEqual(final['screenshot_rows'], 4)
        self.assertEqual(self.sheet_values(final['workbook'], 1)['H13'], '2')
        group, = final['duplicate_groups']
        self.assertIn('组内截图无法确认订单拆分，待人工核实', group['conflict_reasons'])
        rows = self.sheet_values(final['workbook'], 2)
        self.assertTrue(all(rows[f'G{row}'] == '演示平台' for row in range(2, 6)))
        self.assertTrue(all(rows[f'L{row}'] == '重复冲突 DUP-001' and rows[f'A{row}'] == '1'
                            for row in range(2, 6)))
        self.assertEqual({name: (source / name).read_bytes() for name in files}, files)

    def test_parse_failures_are_isolated_and_partial_orders_survive(self):
        records = {
            'bad.png': {'platform': '演示平台', 'orders': {}},
            'partial.png': {'platform': '演示平台', 'orders': [
                {'amount': '2.00'}, [], {'amount': '3.00'},
                {'amount': '不明', 'boundary': '40-50',
                 'merchant': '演示店铺', 'products': ['白纸']}]},
            'bad.pdf': {'number': '00002', 'items': ['演示项目'], 'amount': '不明'},
            'good.pdf': {'number': '00003', 'items': ['演示项目'], 'amount': '9.00'},
            'fields.pdf': {'number': '00004', 'amount': '7.00'},
            'type.pdf': [],
            'invalid.pdf': {'number': '', 'items': None, 'amount': None},
        }
        kinds = {name: 'screenshot' if name.endswith('.png') else 'invoice'
                 for name in [*records, 'missing.pdf']}
        files = {name: name.encode() for name in kinds}
        run, source, _ = self.prepare_mixed(files, kinds, records)
        initial = preview(Namespace(run=run, parsed=run / 'parsed.json'))
        final = finish(Namespace(run=run))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertEqual(initial['screenshot_rows'], 5)
        self.assertEqual(self.sheet_values(final['workbook'], 1)['H13'], '3')
        self.assertEqual(final['parse_failed_screenshots'], 2)
        self.assertEqual(final['parse_failed_invoices'], 5)
        self.assertEqual(self.sheet_values(final['workbook'], 1)['R13'], '6')
        rows = self.sheet_values(final['workbook'], 2)
        self.assertEqual(list(rows.values()).count('待人工拆分'), 2)
        self.assertIn('2', rows.values())
        self.assertIn('3', rows.values())
        self.assertEqual((rows['B6'], rows['C6']), ('演示店铺', '白纸'))
        self.assertEqual(self.sheet_values(final['workbook'], 3)['C4'], '00003')
        reasons = {item['source']: ' '.join(item['issues']) for item in final['files']}
        self.assertIn('订单结构无法解析', reasons['bad.png'])
        self.assertIn('金额格式无法验证', reasons['bad.pdf'])
        self.assertIn('缺少必要字段', reasons['fields.pdf'])
        self.assertIn('数据类型不正确', reasons['type.pdf'])
        self.assertIn('单文件数据验证失败', reasons['invalid.pdf'])
        self.assertIn('未返回解析结果', reasons['missing.pdf'])
        for item in final['files']:
            self.assertTrue(item['evidence'])
            self.assertEqual((source / item['source']).read_bytes(), files[item['source']])

    def test_unclassified_archives_and_summary(self):
        files = {'a/same.png': b'first', 'b/same.png': b'first', 'unknown.pdf': b'document',
                 'other.txt': b'unsupported', 'receipt.png': b'known'}
        kinds = {'a/same.png': 'unclassified', 'b/same.png': 'unclassified',
                 'unknown.pdf': 'unclassified', 'receipt.png': 'screenshot'}
        run, source, _ = self.prepare_mixed(files, kinds, {
            'receipt.png': {'platform': '演示平台', 'orders': [{'amount': '4.00'}]},
        })
        preview(Namespace(run=run, parsed=run / 'parsed.json'))
        final = finish(Namespace(run=run))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertEqual(final['unclassified_files'], 3)
        self.assertEqual(final['unsupported_files'], 1)
        self.assertEqual(self.sheet_values(final['workbook'], 1)['H13'], '1')
        self.assertEqual(final['invoice_rows'], 0)
        self.assertEqual(final['duplicate_groups'], [])
        root = Path(final['workbook']).parent
        for item in final['files']:
            if item['source'] in ('receipt.png', 'other.txt'):
                continue
            name = Path(item['source']).name
            self.assertEqual(item['evidence'], f"evidence/待分类/{item['id']}/{name}")
            self.assertEqual((root / item['evidence']).read_bytes(), files[item['source']])
        self.assertEqual(self.sheet_values(final['workbook'], 4)['B1'], '原始文件名')
        self.assertEqual(self.sheet_values(final['workbook'], 4)['B2'], 'same.png')
        self.assertEqual(self.sheet_values(final['workbook'], 4)['B3'], 'same.png')
        summary = self.sheet_values(final['workbook'], 1)
        self.assertEqual([summary[cell] for cell in ('R30', 'F34', 'F35', 'R32', 'R33')], ['3', '0', '0', '1', '0'])
        with ZipFile(final['workbook']) as workbook:
            self.assertIn('evidence\\待分类\\SRC-001\\same.png'.encode(),
                          workbook.read('xl/worksheets/_rels/sheet4.xml.rels'))
            self.assertIn(b'FFD5DEE8', workbook.read('xl/styles.xml'))
            self.assertIn(b'FFFFF2CC', workbook.read('xl/styles.xml'))
            self.assertIn(b'FFFCE8D5', workbook.read('xl/styles.xml'))
            self.assertIn(b'dataValidation', workbook.read('xl/worksheets/sheet2.xml'))
            self.assertIn(b'conditionalFormatting', workbook.read('xl/worksheets/sheet3.xml'))
        self.assertEqual({name: (source / name).read_bytes() for name in files}, files)

    def test_flight_itineraries_share_standard_invoice_layout(self):
        itinerary = {'number': '00700000000000000021',
                     'items': ['甲机场 → 乙机场 → 丙机场'], 'amount': '342.75', 'business_type': '交通出行'}
        parsed = {
            'a-ordinary.pdf': {'number': '00064', 'items': ['文具', '办公耗材'], 'amount': '48.30',
                               'business_type': '商品采购'},
            'b-itinerary.pdf': itinerary,
            'c-itinerary-copy.pdf': itinerary,
            'd-unclear.pdf': {'number': None, 'items': ['乙机场 → 甲机场'],
                              'amount': None, 'reason': '仅能确认起终点'},
        }
        files = {name: f'synthetic file {name}'.encode() for name in parsed}
        run, _, _ = self.prepare_mixed(files, dict.fromkeys(files, 'invoice'), parsed)
        preview(Namespace(run=run, parsed=run / 'parsed.json'))
        final = finish(Namespace(run=run))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertEqual(final['invoice_rows'], 4)
        self.assertEqual(self.sheet_values(final['workbook'], 1)['R13'], '4')
        group, = final['duplicate_groups']
        self.assertEqual(group['sources'], ['b-itinerary.pdf', 'c-itinerary-copy.pdf'])
        self.assertEqual(group['conflict_reasons'], [])
        rows = self.sheet_values(final['workbook'], 3)
        self.assertEqual((rows['C1'], rows['D1'], rows['E1'], rows['F1']),
                         ('发票号码', '项目名称', '业务类型', '价税合计（小写）'))
        self.assertEqual((rows['C2'], rows['D2'], rows['E2']), ('00064', '文具\n办公耗材', '商品采购'))
        self.assertEqual((rows['C3'], rows['D3'], rows['E3'], rows['F3'], rows['G3']),
                         (itinerary['number'], itinerary['items'][0], '交通出行', '342.75', '正常'))
        self.assertEqual((rows.get('C5'), rows.get('F5'), rows['G5'], rows['I5']),
                         (None, None, '待人工核实', '待判断'))
        root = Path(final['workbook']).parent
        for item in final['files']:
            self.assertEqual(item['evidence'], f"evidence/标准发票/{item['source']}")
            self.assertEqual((root / item['evidence']).read_bytes(), files[item['source']])

    def test_bad_screenshot_group_and_numberless_invoices_are_protected(self):
        files = {'ok.png': b'same', 'error.png': b'same', 'one.pdf': b'one', 'two.pdf': b'two'}
        run, source, _ = self.prepare_mixed(files, {
            'ok.png': 'screenshot', 'error.png': 'screenshot', 'one.pdf': 'invoice', 'two.pdf': 'invoice',
        }, {
            'ok.png': {'platform': '演示平台', 'orders': [{'amount': '10.00'}]},
            'one.pdf': {'number': None, 'items': ['项目'], 'amount': '10.00'},
            'two.pdf': {'number': None, 'items': ['项目'], 'amount': '10.00'},
        })
        preview(Namespace(run=run, parsed=run / 'parsed.json'))
        final = finish(Namespace(run=run))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertEqual(len(final['duplicate_groups']), 1)
        group = final['duplicate_groups'][0]
        self.assertIn('解析失败', ' '.join(group['conflict_reasons']))
        self.assertEqual(self.sheet_values(final['workbook'], 1)['H13'], '1')
        self.assertEqual(self.sheet_values(final['workbook'], 1)['L33'], '2')
        self.assertTrue(all(item['evidence'] for item in final['files']))
        self.assertEqual({name: (source / name).read_bytes() for name in files}, files)

    def test_corrupt_payload_is_global_and_retryable(self):
        run, _, prepared = self.prepare_mixed({'one.pdf': b'synthetic'}, {'one.pdf': 'invoice'},
                                              {'one.pdf': {'number': None, 'items': None, 'amount': None}})
        parsed = run / 'parsed.json'
        valid = parsed.read_bytes()
        for invalid in ('{', '[]', '{"UNKNOWN":{}}'):
            parsed.write_text(invalid, encoding='utf-8')
            with self.assertRaises(ValueError):
                preview(Namespace(run=run, parsed=parsed))
            self.assertFalse(Path(prepared['output']).exists())
        parsed.write_bytes(valid)
        self.assertEqual(preview(Namespace(run=run, parsed=parsed))['invoice_rows'], 1)

    def test_copy_failure_is_visible_and_verify_checks_original_content(self):
        run, source, _ = self.prepare_mixed({'unknown.pdf': b'12345'}, {'unknown.pdf': 'unclassified'}, {})
        with patch('invoice.input_file', side_effect=OSError('模拟复制失败')):
            preview(Namespace(run=run, parsed=run / 'parsed.json'))
        final = finish(Namespace(run=run))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertEqual(final['evidence_copy_failures'], 1)
        self.assertEqual(final['files'][0]['status'], '证据复制失败')
        self.assertIsNone(final['files'][0]['evidence'])
        self.assertEqual(self.sheet_values(final['workbook'], 4)['G2'], '证据不可用')
        with ZipFile(final['workbook']) as workbook:
            self.assertNotIn(b'<hyperlink ', workbook.read('xl/worksheets/sheet4.xml'))
        original = source / 'unknown.pdf'
        before = original.stat()
        original.write_bytes(b'54321')
        os.utime(original, ns=(before.st_atime_ns, before.st_mtime_ns))
        with self.assertRaisesRegex(ValueError, '原始输入'):
            verify(Namespace(run=run))

    def test_verify_rejects_wrong_source_links_and_missing_notes(self):
        run, _, _ = self.prepare_mixed(
            {'receipt.png': b'receipt', 'unknown.pdf': b'document'},
            {'receipt.png': 'screenshot', 'unknown.pdf': 'unclassified'},
            {},
        )
        initial = preview(Namespace(run=run, parsed=run / 'parsed.json'))
        workbook = Path(initial['workbook'])
        original = workbook.read_bytes()
        for part, before, after, message in [
            ('xl/worksheets/_rels/sheet4.xml.rels', b'unknown.pdf', b'wrong.pdf', '链接'),
            ('xl/comments1.xml', b'ref="N2"', b'ref="N3"', 'Notes'),
            ('xl/workbook.xml', '待分类文件'.encode(), '其他'.encode(), '工作表'),
        ]:
            with self.subTest(part=part):
                with ZipFile(BytesIO(original)) as source, ZipFile(workbook, 'w') as target:
                    for name in source.namelist():
                        data = source.read(name)
                        if name == part:
                            self.assertIn(before, data)
                            data = data.replace(before, after)
                        target.writestr(name, data)
                with self.assertRaisesRegex(ValueError, message):
                    verify(Namespace(run=run))
        workbook.write_bytes(original)
        self.assertEqual(verify(Namespace(run=run)), initial)
        next(Path(initial['workbook']).parent.rglob('unknown.pdf')).unlink()
        with self.assertRaisesRegex(ValueError, '证据文件'):
            verify(Namespace(run=run))

    def test_invoice_checkbox_defaults_are_typed_and_use_original_basename(self):
        expected = {
            'invoice001.pdf': False, '发票_替票.pdf': True, '京东替票.png': True,
            '非替票.pdf': True, '替票发票001.pdf': True, 'flight-itinerary.pdf': False,
            '替票目录/invoice002.pdf': False, 'a/same.pdf': False, 'b/same.pdf': False,
            '航班替票.pdf': True,
        }
        files = {name: name.encode() for name in expected}
        parsed = {name: {'number': str(index), 'items': ['甲地 → 乙地'], 'amount': '10.25'}
                  for index, name in enumerate(files, 1)}
        run, source, state = self.prepare_mixed(files, dict.fromkeys(files, 'invoice'), parsed)
        initial = preview(Namespace(run=run, parsed=run / 'parsed.json'))
        workbook = Path(initial['workbook'])
        final = finish(Namespace(run=run))
        self.assertEqual(verify(Namespace(run=run)), final)
        rows = self.sheet_values(workbook, 3)
        self.assertEqual([rows[col + '1'] for col in 'ABCDEFGHIJKL'],
                         ['是否计入', '记录编号', '发票号码', '项目名称', '业务类型', '价税合计（小写）',
                          '解析状态', '是否为替票', '重复标识', '备注', '源文件', '人工审核情况'])
        with ZipFile(workbook) as archive:
            controls = self.form_controls(archive, 3)
            ws = ElementTree.fromstring(archive.read('xl/worksheets/sheet3.xml'))
            cells = {cell.attrib['r']: cell for cell in ws.iter(f'{MAIN_NS}c')}
            sheet_styles = ElementTree.fromstring(archive.read('xl/styles.xml'))
            formats = sheet_styles.find(f'{MAIN_NS}cellXfs')
            checkbox_format = formats[int(cells['H2'].get('s'))]
            border = sheet_styles.find(f'{MAIN_NS}borders')[int(checkbox_format.get('borderId'))]
            self.assertEqual(border.find(f'{MAIN_NS}right/{MAIN_NS}color').get('rgb'), 'FFD5DEE8')
            self.assertIn(b'FFFFF2CC', archive.read('xl/styles.xml'))
            self.assertIn(b'TableStyleMedium2', archive.read('xl/tables/table2.xml'))
            self.assertIn(b'showRowStripes="1"', archive.read('xl/tables/table2.xml'))
            self.assertNotIn('xl/comments1.xml', archive.namelist())
            for index, entry in enumerate(state['files'], 2):
                self.assertEqual(rows[f'H{index}'], str(int(expected[entry['path']])))
                self.assertEqual(rows[f'Q{index}'], rows[f'H{index}'])
                self.assertEqual(rows[f'E{index}'], '待判断')
                self.assertEqual(cells[f'H{index}'].get('t'), 'b')
                self.assertTrue(rows[controls[f'H{index}']] == rows[f'H{index}'])
                self.assertTrue(rows[controls[f'A{index}']] == rows[f'A{index}'])
                self.assertEqual(rows[f'A{index}'], '1')
                self.assertIsNone(rows[f'J{index}'])
                self.assertIn('INDEX(', cells[f'H{index}'].findtext(f'{MAIN_NS}f'))
        self.assertEqual({name: (source / name).read_bytes() for name in files}, files)

    def edit_workbook(self, path, changes, notes=None):
        """Simulate Excel saving typed cells and Notes without changing the schema."""
        with ZipFile(path) as original:
            parts = {name: original.read(name) for name in original.namelist()}
            controls = {number: self.form_controls(original, number) for number in changes}
        for number, values in changes.items():
            part = f'xl/worksheets/sheet{number}.xml'
            sheet = ElementTree.fromstring(parts[part])
            cells = {cell.get('r'): cell for cell in sheet.iter(f'{MAIN_NS}c')}
            for address, value in values.items():
                # WPS edits the linked Boolean slot. The visible formula stays intact.
                cell = cells[controls[number].get(address, address) if isinstance(value, bool) else address]
                cell[:] = []
                if isinstance(value, str):
                    cell.set('t', 'inlineStr')
                    block = ElementTree.SubElement(cell, f'{MAIN_NS}is')
                    ElementTree.SubElement(block, f'{MAIN_NS}t').text = value
                elif value is not None:
                    cell.set('t', 'b' if isinstance(value, bool) else 'n')
                    ElementTree.SubElement(cell, f'{MAIN_NS}v').text = str(int(value) if isinstance(value, bool) else value)
                else:
                    cell.attrib.pop('t', None)
            parts[part] = ElementTree.tostring(sheet, encoding='utf-8')
        for address, value in (notes or {}).items():
            part = 'xl/comments1.xml'
            doc = ElementTree.fromstring(parts[part])
            comment = doc.find(f'.//{MAIN_NS}comment[@ref="{address}"]')
            comment.find(f'.//{MAIN_NS}t').text = value
            parts[part] = ElementTree.tostring(doc, encoding='utf-8')
        with ZipFile(path, 'w') as archive:
            for name, data in parts.items():
                archive.writestr(name, data)

    def test_checkbox_and_remark_edits_survive_rerun_by_source_and_order_identity(self):
        files = {'a.png': b'two cards', 'b.png': b'two cards', 'a-替票.pdf': b'original a',
                 'b.pdf': b'original b', 'changed.pdf': b'old original'}
        kinds = {name: 'invoice' if name.endswith('.pdf') else 'screenshot' for name in files}
        cards = [{'amount': '12', 'boundary': '10-50'}, {'amount': None, 'boundary': '60-100', 'reason': '待复核'}]
        parsed = {name: ({'items': ['示例'], 'amount': '20', 'number': str(index)}
                         if kinds[name] == 'invoice' else {'platform': '演示', 'orders': cards})
                  for index, name in enumerate(files, 1)}
        run, _, _ = self.prepare_mixed(files, kinds, parsed)
        workbook = Path(preview(Namespace(run=run, parsed=run / 'parsed.json'))['workbook'])
        self.edit_workbook(workbook, {
            2: {'A2': False, 'I3': 15, 'K2': '待确认', 'K3': '无需替票', 'M2': '第一笔', 'M3': '第二笔', 'M4': '不同来源'},
            3: {'A2': False, 'H2': False, 'H3': True, 'H4': True, 'J2': '保留发票备注', 'D3': '人工项目'},
        }, {'I3': '同格 Note 独立于备注'})
        previous = workbook.read_bytes()
        finish(Namespace(run=run))
        self.assertEqual(workbook.read_bytes(), previous)

        files = {'0.pdf': b'new invoice', **files, 'changed.pdf': b'changed content'}
        kinds['0.pdf'] = 'invoice'
        parsed['0.pdf'] = {'number': '0000', 'items': ['新增'], 'amount': '1'}
        parsed['a.png'] = {'platform': '演示', 'orders': list(reversed(cards))}
        rerun, _, _ = self.prepare_mixed(files, kinds, parsed, 'rerun')
        preview(Namespace(run=rerun, parsed=rerun / 'parsed.json', previous_workbook=workbook))
        final = finish(Namespace(run=rerun))
        self.assertEqual(verify(Namespace(run=rerun)), final)
        image_rows = self.sheet_values(final['workbook'], 2)
        self.assertEqual([image_rows[f'M{i}'] for i in (2, 3, 4)], ['第二笔', '第一笔', '不同来源'])
        self.assertEqual([image_rows[f'K{i}'] for i in (2, 3, 4, 5)], ['无需替票', '待确认', '需要替票', '需要替票'])
        self.assertEqual((image_rows['A2'], image_rows['A3'], image_rows['A4']), ('1', '0', '1'))
        self.assertEqual((image_rows['I2'], image_rows['J2']), ('15', '人工已补齐'))
        inv_rows = self.sheet_values(final['workbook'], 3)
        self.assertEqual([inv_rows[f'A{i}'] for i in range(2, 6)], ['1', '0', '1', '1'])
        self.assertEqual([inv_rows[f'H{i}'] for i in range(2, 6)], ['0', '0', '1', '0'])
        self.assertEqual((inv_rows['J3'], inv_rows['D4']), ('保留发票备注', '人工项目'))
        with ZipFile(final['workbook']) as archive:
            comments = ElementTree.fromstring(archive.read('xl/comments1.xml'))
            notes = {cell.get('ref'): ''.join(text.text for text in cell.iter(f'{MAIN_NS}t'))
                     for cell in comments.iter(f'{MAIN_NS}comment')}
            self.assertIn('同格 Note 独立于备注', notes['I2'])
            self.assertIn('是否计入', notes['A3'])
            self.assertIn('替票状态', notes['K3'])
            self.assertNotEqual(notes['I2'], image_rows['M2'])
        self.assertEqual(workbook.read_bytes(), previous)

    def test_formula_totals_use_true_inclusion_and_both_invoice_categories(self):
        files = {
            'a.png': b'same screenshot', 'b.png': b'same screenshot',
            'c.png': b'conflict screenshot', 'd.png': b'conflict screenshot',
            'e.png': b'missing', 'f.png': b'placeholder', 'unknown.pdf': b'unclassified',
            'a-替票.pdf': b'invoice a', 'b-copy.pdf': b'invoice b', 'c.pdf': b'invoice c',
            'd.pdf': b'invoice d', 'e.pdf': b'invoice e', 'f.pdf': b'invoice f', 'g.pdf': b'invoice g',
        }
        kinds = {name: ('unclassified' if name == 'unknown.pdf' else
                        'screenshot' if name.endswith('.png') else 'invoice') for name in files}
        parsed = {f'{name}.png': {'platform': '演示', 'orders': orders} for name, orders in [
            ('a', [{'amount': '10'}, {'amount': '20'}]), ('b', [{'amount': '10'}, {'amount': '20'}]),
            ('c', [{'amount': '31'}]), ('d', [{'amount': '32'}]), ('e', [{'amount': None}]), ('f', None),
        ]}
        for name, number, item, value in [
            ('a-替票.pdf', '01', '示例', '10.50'), ('b-copy.pdf', '01', '示例', '10.50'),
            ('c.pdf', '02', '甲机场 → 乙机场', '20'), ('d.pdf', '03', '示例', '200'),
            ('e.pdf', '03', '冲突项目', '300'), ('f.pdf', '04', '缺失金额', None),
            ('g.pdf', None, '缺失号码', '500'),
        ]:
            parsed[name] = {'number': number, 'items': [item], 'amount': value}
        run, _, _ = self.prepare_mixed(files, kinds, parsed)
        initial = preview(Namespace(run=run, parsed=run / 'parsed.json'))
        workbook = Path(initial['workbook'])
        totals = self.sheet_values(workbook, 1)
        self.assertEqual([float(totals[f'H{i}']) for i in range(13, 20)], [7, 7, 0, 0, 0, 123, 0])
        self.assertEqual([float(totals[f'R{i}']) for i in range(13, 20)], [7, 1, 6, 10.5, 1030.5, 1041, 1])
        self.assertEqual([float(totals[f'L{i}']) for i in range(28, 34)], [2, 6, 2, 4, 2, 1])
        self.assertEqual([float(totals[cell]) for cell in ('A10', 'F10')], [1041, 112.5])
        self.edit_workbook(workbook, {2: {'K2': '无需替票', 'A4': False, 'K6': '待确认', 'K7': '无需替票'},
                                      3: {'A3': False, 'A5': False, 'F7': '金额待确认'}})
        rerun, _, _ = self.prepare_mixed(files, kinds, parsed, 'totals')
        result = preview(Namespace(run=rerun, parsed=rerun / 'parsed.json', previous_workbook=workbook))
        result_path = result['workbook']
        totals = self.sheet_values(result_path, 1)
        expected = {'H13': 6, 'H14': 3, 'H15': 1, 'H16': 2, 'H17': 0, 'H18': 40, 'H19': 42,
                    'R13': 5, 'R14': 1, 'R15': 4, 'R16': 10.5, 'R17': 820, 'R18': 830.5, 'R19': 1,
                    'H23': 1, 'H24': 10, 'R23': 2, 'R24': 210.5, 'F28': 1, 'F29': 1, 'F30': 1,
                    'A10': 872.5, 'F10': 29.5, 'I10': 42, 'N10': 830.5}
        for cell, value in expected.items():
            self.assertEqual(float(totals[cell]), value, cell)
        with ZipFile(result_path) as archive:
            xml = ElementTree.fromstring(archive.read('xl/worksheets/sheet1.xml'))
            formulas = {cell.get('r'): cell.findtext(f'{MAIN_NS}f') for cell in xml.iter(f'{MAIN_NS}c')}
            self.assertEqual(formulas['A10'], 'H19+R18')
            self.assertEqual(formulas['F10'], 'MAX(0,H18-R16)')
            self.assertIn('ScreenshotRows[是否计入],TRUE', formulas['H18'])
            self.assertIn('ScreenshotRows[是否计入],TRUE', formulas['H19'])
            self.assertIn('InvoiceRows[是否计入],TRUE', formulas['R16'])
            self.assertIn('InvoiceRows[是否为替票],TRUE', formulas['R16'])
            self.assertIn('InvoiceRows[是否为替票],FALSE', formulas['R17'])
            self.assertIn('ScreenshotRows[是否计入],FALSE', formulas['H24'])
            self.assertIn('InvoiceRows[是否计入],FALSE', formulas['R24'])

    def test_nonstandard_dispatch_preserves_records_and_source_identity(self):
        cases = {
            '01-one.png': [{'merchant': '甲店', 'amount': '12', 'boundary': '10-80', 'business_type': '商品采购'}],
            '02-three.png': [{'amount': str(value), 'boundary': f'{value * 20}-{value * 20 + 15}',
                              'business_type': '餐饮'} for value in (1, 2, 3)],
            '03-same-shop.png': [{'merchant': '甲店', 'amount': str(value),
                                  'boundary': f'{value * 20}-{value * 20 + 15}'} for value in (4, 5)],
            '04-products.png': [{'products': ['纸张', '文件夹'], 'amount': '20', 'business_type': '商品采购'}],
            '05-payments.png': [{'amount': str(value), 'boundary': f'{value * 20}-{value * 20 + 15}'}
                                for value in (6, 7, 8, 9, 10)],
            '06-order-and-payment.png': [{'amount': '19', 'business_type': '维修维护'}],
            '07-discount.png': [{'amount': '17', 'remark': '优惠金额 3 元'}],
            '08-list-totals.png': [{'amount': '15'}, {'amount': '25'}],
            '09-unclear-money.png': [{'amount': None, 'reason': '无法确认金额属于实付', 'business_type': '其他业务'}],
            '10-unclear-split.png': None,
            '11-partial.png': [{'merchant': '乙店', 'amount': None, 'reason': '仅看清交易对象'}, None],
            '12-no-event.png': [],
            '13-duplicate.png': [{'merchant': '甲店', 'amount': '12', 'boundary': '10-80', 'business_type': '商品采购'}],
        }
        distinct = {name: f'synthetic {name}'.encode() for name in cases}
        distinct['13-duplicate.png'] = distinct['01-one.png']
        parsed = {name: {'platform': '演示', 'orders': orders} for name, orders in cases.items()}
        kinds = dict.fromkeys(cases, 'nonstandard')
        for name, kind, record in [
            ('screen.png', 'screenshot', {'platform': '京东', 'orders': [{'amount': '40'}]}),
            ('invoice.png', 'invoice',
             {'number': '1001', 'items': ['办公用品'], 'amount': '30', 'business_type': '商品采购'}),
            ('替票.pdf', 'invoice', {'number': '1002', 'items': ['服务'], 'amount': '30.50'}),
            ('unreadable.jpg', 'unclassified', None),
            ('non-invoice.pdf', 'nonstandard', None),
        ]:
            distinct[name], kinds[name] = name.encode(), kind
            if record is not None:
                parsed[name] = record
        run, source, state = self.prepare_mixed(distinct, kinds, parsed)
        self.assertEqual(next(entry for entry in state['files'] if entry['path'] == 'non-invoice.pdf')['kind'],
                         'unclassified')
        with self.assertRaisesRegex(ValueError, '四表审核兼容模式'):
            preview(Namespace(run=run, parsed=run / 'parsed.json', review_compatible=True))
        preview(Namespace(run=run, parsed=run / 'parsed.json'))
        final = finish(Namespace(run=run))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertIn('review_workbench', final)
        self.assertIn('review_workbench_import', final)
        html = Path(final['workbook']).parent / '审核工作台' / '发票审核.html'
        payload = json.loads(re.search(r'<script id="preloaded-review"[^>]*>([^<]+)</script>',
                                       html.read_text(encoding='utf-8'))[1])
        nonstandard = [row for row in payload['records'] if row['kind'] == 'nonstandard']
        self.assertEqual(len(nonstandard), final['nonstandard_rows'])
        self.assertEqual(nonstandard[0]['excel'], {'sheet': '非标准图片明细', 'row': 2,
                                                  'cells': {'merchant': 'B2', 'products': 'C2', 'paid': 'I2',
                                                            'status': 'O2', 'id': 'E2'}})
        self.assertEqual(nonstandard[0]['status'], '未审核')
        self.assertEqual((final['screenshot_rows'], final['invoice_rows'], final['unclassified_files']), (1, 2, 3))
        workbook_path = Path(final['workbook'])
        rows = self.sheet_values(workbook_path, 5)
        link_targets = {}
        with ZipFile(workbook_path) as archive:
            book = ElementTree.fromstring(archive.read('xl/workbook.xml'))
            self.assertEqual([sheet.get('name') for sheet in book.iter(f'{MAIN_NS}sheet')],
                             ['统计总览', '截图订单明细', '标准发票明细', '待分类文件', '非标准图片明细'])
            sheet_path = 'xl/worksheets/sheet5.xml'
            sheet = ElementTree.fromstring(archive.read(sheet_path))
            relationships = sheet_relationships(archive, sheet_path)
            for link in sheet.iter(f'{MAIN_NS}hyperlink'):
                relation = next(value for key, value in link.attrib.items() if key.endswith('}id'))
                link_targets[link.get('ref')] = relationships[relation]['Target'].replace('\\', '/')
            self.assertEqual(len(self.form_controls(archive, 5)), final['nonstandard_rows'])
        expected_rows = 0
        known_amount = 0
        for file in final['files']:
            name, evidence = file['source'], file['evidence']
            self.assertEqual((workbook_path.parent / evidence).read_bytes(), (source / name).read_bytes())
            if file['kind'] != 'nonstandard':
                continue
            classified = cases[name] or [None]
            self.assertEqual(evidence, f"evidence/非标准图片/{file['id']}/{name}")
            for record in classified:
                expected_rows += 1
                index = expected_rows + 1
                cell = lambda column: rows.get(f'{column}{index}')
                self.assertEqual((cell('E'), cell('F'), cell('A'), link_targets[f'N{index}']),
                                 (f'NSR-{expected_rows:03}', file['id'], '0', evidence))
                if record is None:
                    self.assertEqual((cell('H'), cell('I'), cell('J'), cell('D')),
                                     ('待人工拆分', None, '不适用', '待判断'))
                    continue
                paid = record['amount']
                known_amount += int(paid or 0)
                self.assertEqual((cell('B'), cell('C'), cell('D'), cell('M')),
                                 (record.get('merchant'), '\n'.join(record.get('products', [])) or None,
                                  record.get('business_type', '待判断'), record.get('remark')))
                self.assertEqual((cell('H'), cell('I'), cell('J'), cell('K')),
                                 ('正常', paid, '待人工核实' if paid is None else '识别正常', '需要替票'))
        self.assertEqual((final['nonstandard_rows'], final['duplicate_screenshot_groups']), (expected_rows, 1))
        self.assertEqual((rows['L2'], rows[f'L{expected_rows + 1}']), ('重复组 DUP-001', '重复组 DUP-001'))
        summary = self.sheet_values(workbook_path, 1)
        self.assertEqual([float(summary[cell]) for cell in ('H13', 'H18', 'H23', 'H24', 'A10', 'F10', 'F30')],
                         [1, 40, expected_rows, known_amount, 60.5, 9.5, 2])

    def test_business_type_validation_and_rerun_preserve_manual_choices(self):
        files = {'general.png': b'transactions', 's.png': b'standard', 'f.pdf': b'invoice'}
        kinds = {'general.png': 'nonstandard', 's.png': 'screenshot', 'f.pdf': 'invoice'}
        orders = [{'boundary': f'{i * 50}-{i * 50 + 40}', 'amount': '10', 'business_type': option}
                  for i, option in enumerate((*BUSINESS_TYPES, '自行创建类别'))]
        parsed = {'general.png': {'platform': '支付平台', 'orders': orders},
                  's.png': {'platform': '京东', 'orders': [{'amount': 20, 'business_type': '商品采购'}]},
                  'f.pdf': {'number': '001', 'items': ['会议服务'], 'amount': 5, 'business_type': '会议培训'}}
        run, _, _ = self.prepare_mixed(files, kinds, parsed)
        before = Path(preview(Namespace(run=run, parsed=run / 'parsed.json'))['workbook'])
        before_rows = self.sheet_values(before, 5)
        self.assertEqual([before_rows[f'D{i}'] for i in range(2, 19)],
                         [*BUSINESS_TYPES, '待判断'])
        self.edit_workbook(before, {
            2: {'D2': '设备资产'}, 3: {'E2': '专业服务'},
            5: {'A2': True, 'D2': '专业服务', 'I2': 15, 'K2': '无需替票', 'M2': '保留非标准备注'},
        })
        self.assertEqual(verify(Namespace(run=run))['nonstandard_rows'], 17)
        parsed['general.png']['orders'] = list(reversed(orders))
        rerun, _, _ = self.prepare_mixed(files, kinds, parsed, 'business-rerun')
        preview(Namespace(run=rerun, parsed=rerun / 'parsed.json', previous_workbook=before))
        after = finish(Namespace(run=rerun))
        self.assertEqual(verify(Namespace(run=rerun)), after)
        self.assertEqual(self.sheet_values(after['workbook'], 2)['D2'], '设备资产')
        self.assertEqual(self.sheet_values(after['workbook'], 3)['E2'], '专业服务')
        rows = self.sheet_values(after['workbook'], 5)
        self.assertEqual([rows[cell] for cell in ('A18', 'D18', 'I18', 'K18', 'M18')],
                         ['1', '专业服务', '15', '无需替票', '保留非标准备注'])
        self.assertTrue(all(rows[f'A{i}'] == '0' for i in range(2, 18)))
        self.assertEqual(rows['W18'], '商品采购')
        summary = self.sheet_values(after['workbook'], 1)
        self.assertEqual([float(summary[cell]) for cell in ('H13', 'H19', 'A10', 'F10')], [2, 15, 20, 20])
        self.assertEqual(after['nonstandard_rows'], 17)
        self.assertEqual(len(list((Path(after['workbook']).parent / 'evidence/非标准图片').glob('*/*'))), 1)
        with ZipFile(after['workbook']) as archive:
            for sheet, column, address in [(2, 'D', 'D2'), (3, 'E', 'E2'), (5, 'D', 'D18')]:
                path = f'xl/worksheets/sheet{sheet}.xml'
                doc = ElementTree.fromstring(archive.read(path))
                rules = list(doc.iter(f'{MAIN_NS}dataValidation'))
                rule = next(rule for rule in rules if rule.get('sqref').startswith(f'{column}2:'))
                self.assertEqual(rule.findtext(f'{MAIN_NS}formula1').strip('"').split(','), list(BUSINESS_TYPES))
                rels = sheet_relationships(archive, path)
                self.assertIn('业务类型', sheet_notes(archive, path, rels)[address])

    def test_image_duplicate_group_spans_routes_without_changing_defaults(self):
        files = dict.fromkeys(('a.png', 'b.png', 'c.png'), b'same image')
        kinds = {'a.png': 'nonstandard', 'b.png': 'screenshot', 'c.png': 'nonstandard'}
        parsed = dict.fromkeys(files, {'platform': '演示', 'orders': [{'amount': '10', 'boundary': '10-30'}]})
        run, _, _ = self.prepare_mixed(files, kinds, parsed)
        preview(Namespace(run=run, parsed=run / 'parsed.json'))
        final = finish(Namespace(run=run))
        group, = final['duplicate_groups']
        self.assertEqual((group['sources'], group['record_count']), (list(files), 3))
        self.assertIn('相同图片使用了不同的解析通道', group['conflict_reasons'])
        self.assertEqual(self.sheet_values(final['workbook'], 5)['A2'], '0')
        self.assertEqual(self.sheet_values(final['workbook'], 2)['A2'], '1')
        self.assertEqual(verify(Namespace(run=run)), final)

    def test_review_layout_migrates_to_five_sheets_with_manual_edits(self):
        files = {'a.png': b'one order', 'b.pdf': b'invoice'}
        kinds = {'a.png': 'screenshot', 'b.pdf': 'invoice'}
        parsed = {'a.png': {'platform': '京东', 'orders': [
            {'amount': None, 'boundary': '10-60', 'reason': '待补齐', 'products': ['笔记本']}]},
            'b.pdf': {'number': '0001', 'items': ['咨询'], 'amount': '19'}}
        run, _, _ = self.prepare_mixed(files, kinds, parsed)
        old = Path(preview(Namespace(run=run, parsed=run / 'parsed.json', review_compatible=True))['workbook'])
        self.edit_workbook(old, {2: {'A2': False, 'H2': 12, 'J2': '无需替票', 'L2': '旧截图备注'},
                                 3: {'G2': True, 'I2': '旧发票备注'}},
                           {'H2': 'WPS 核实金额'})
        self.assertIn('review_workbench', finish(Namespace(run=run)))

        parsed['a.png']['orders'][0]['business_type'] = '商品采购'
        parsed['b.pdf']['business_type'] = '专业服务'
        rerun, _, _ = self.prepare_mixed(files, kinds, parsed, 'review-migration')
        preview(Namespace(run=rerun, parsed=rerun / 'parsed.json', previous_workbook=old))
        result = finish(Namespace(run=rerun))
        self.assertEqual(verify(Namespace(run=rerun)), result)
        screenshot = self.sheet_values(result['workbook'], 2)
        invoice = self.sheet_values(result['workbook'], 3)
        self.assertEqual([screenshot[cell] for cell in ('A2', 'D2', 'I2', 'J2', 'K2', 'M2')],
                         ['0', '商品采购', '12', '人工已补齐', '无需替票', '旧截图备注'])
        self.assertEqual([invoice[cell] for cell in ('C2', 'E2', 'F2', 'H2', 'J2')],
                         ['0001', '专业服务', '19', '1', '旧发票备注'])
        with ZipFile(result['workbook']) as archive:
            path = 'xl/worksheets/sheet2.xml'
            self.assertIn('WPS 核实金额', sheet_notes(archive, path, sheet_relationships(archive, path))['I2'])

    def test_dashboard_gap_floor_and_missing_amounts(self):
        files = {'a.png': b'orders', 'a-替票.pdf': b'replacement', 'b-替票.pdf': b'missing total'}
        kinds = {'a.png': 'screenshot', 'a-替票.pdf': 'invoice', 'b-替票.pdf': 'invoice'}
        for covered, gap in [('30.50', 9.5), ('40.00', 0), ('50.00', 0)]:
            with self.subTest(replacement_total=covered):
                parsed = {
                    'a.png': {'platform': '演示', 'orders': [{'amount': '40'}, {'amount': None}]},
                    'a-替票.pdf': {'number': '001', 'items': ['项目'], 'amount': covered},
                    'b-替票.pdf': {'number': '002', 'items': ['项目'], 'amount': None},
                }
                run, _, _ = self.prepare_mixed(files, kinds, parsed, f'gap-{covered}')
                result = preview(Namespace(run=run, parsed=run / 'parsed.json'))
                values = self.sheet_values(result['workbook'], 1)
                self.assertEqual([float(values[cell]) for cell in ('H13', 'H14', 'H18', 'R14', 'R16',
                                                                 'R19', 'F29', 'A10', 'F10')],
                                 [2, 2, 40, 2, float(covered), 1, 1, float(covered), gap])

    def test_dashboard_layout_and_gap_formula_are_verified(self):
        run, _, _ = self.prepare_mixed({'a.png': b'order'}, {'a.png': 'screenshot'},
                                       {'a.png': {'platform': '演示', 'orders': [{'amount': '40'}]}})
        result = preview(Namespace(run=run, parsed=run / 'parsed.json'))
        workbook = Path(result['workbook'])
        values = self.sheet_values(workbook, 1)
        expected = {
            'A2': '发票整理总览', 'A5': '整理时间', 'G5': '输入文件夹', 'M5': '重复检测结果',
            'A9': '全部金额', 'F9': '待补替票金额', 'I9': '图片无需替票金额', 'N9': '标准发票总金额',
            'A12': '图片订单统计', 'K12': '标准发票统计', 'A21': '未计入数据',
            'A22': '未计入图片订单', 'K22': '未计入标准发票', 'A26': '数据质量与异常',
            'A27': '解析与识别', 'G27': '重复检测', 'M27': '文件处理',
        }
        self.assertEqual({cell: values[cell] for cell in expected}, expected)
        summary_part = 'xl/worksheets/sheet1.xml'
        with ZipFile(workbook) as archive:
            parts = {name: archive.read(name) for name in archive.namelist()}
        sheet = ElementTree.fromstring(parts[summary_part])
        self.assertEqual(sheet.find(f'{MAIN_NS}cols/{MAIN_NS}col[@hidden="1"]').get('min'), '19')
        self.assertEqual(sheet.find(f'{MAIN_NS}cols/{MAIN_NS}col[@hidden="1"]').get('max'), '27')
        self.assertEqual(sheet.find(f'{MAIN_NS}sheetViews/{MAIN_NS}sheetView').get('showGridLines'), '0')
        self.assertEqual(sheet.find(f'{MAIN_NS}pageSetup').get('orientation'), 'landscape')
        cells = {cell.get('r'): cell for cell in sheet.iter(f'{MAIN_NS}c')}
        styles = ElementTree.fromstring(parts['xl/styles.xml'])
        formats = styles.find(f'{MAIN_NS}cellXfs')
        number_formats = {fmt.get('numFmtId'): fmt.get('formatCode')
                          for fmt in styles.findall(f'{MAIN_NS}numFmts/{MAIN_NS}numFmt')}
        for address in ('A10', 'F10', 'I10', 'N10', 'H18', 'R16', 'H24', 'R24'):
            self.assertEqual(number_formats[formats[int(cells[address].get('s'))].get('numFmtId')], '#,##0.00')
        verify(Namespace(run=run))
        cells['F10'].find(f'{MAIN_NS}f').text = 'H18-R16'
        parts[summary_part] = ElementTree.tostring(sheet, encoding='utf-8')
        with ZipFile(workbook, 'w') as archive:
            for name, data in parts.items():
                archive.writestr(name, data)
        with self.assertRaisesRegex(ValueError, '待补替票金额'):
            verify(Namespace(run=run))

    def test_rerun_uses_the_manually_corrected_invoice_number_for_detection(self):
        files = {'a.pdf': b'synthetic invoice A', 'b.pdf': b'synthetic invoice B'}
        kinds = dict.fromkeys(files, 'invoice')
        parsed = {'a.pdf': {'number': '001', 'items': ['项目'], 'amount': '10'},
                  'b.pdf': {'number': None, 'items': ['项目'], 'amount': '12'}}
        run, _, _ = self.prepare_mixed(files, kinds, parsed)
        previous = Path(preview(Namespace(run=run, parsed=run / 'parsed.json'))['workbook'])
        self.assertEqual(self.sheet_values(previous, 3)['I3'], '待判断')
        self.edit_workbook(previous, {3: {'C3': '001', 'F3': 10}})
        rerun, _, _ = self.prepare_mixed(files, kinds, parsed, 'invoice-number')
        result = preview(Namespace(run=rerun, parsed=rerun / 'parsed.json', previous_workbook=previous))
        group, = result['duplicate_groups']
        self.assertEqual(group['conflict_reasons'], [])
        rows = self.sheet_values(result['workbook'], 3)
        self.assertEqual([rows[cell] for cell in ('C3', 'F3', 'G3', 'I2', 'I3')],
                         ['001', '10', '正常', '重复组 DUP-001', '重复组 DUP-001'])

    def test_verify_rejects_boolean_cells_when_form_control_is_mislinked(self):
        run, _, _ = self.prepare_mixed({'a.pdf': b'synthetic invoice'}, {'a.pdf': 'invoice'},
            {'a.pdf': {'number': '001', 'items': ['项目'], 'amount': '10'}})
        workbook = Path(preview(Namespace(run=run, parsed=run / 'parsed.json'))['workbook'])
        with ZipFile(BytesIO(workbook.read_bytes())) as original, ZipFile(workbook, 'w') as edited:
            for name in original.namelist():
                data = original.read(name)
                if name.endswith('.vml'):
                    data = re.sub(rb'<x:FmlaLink>\$([A-Z]+)\$2</x:FmlaLink>',
                                  rb'<x:FmlaLink>$\1$3</x:FmlaLink>', data, count=1)
                edited.writestr(name, data)
        self.assertEqual(self.sheet_values(workbook, 3)['A2'], '1')
        with self.assertRaisesRegex(ValueError, '表单复选框'):
            verify(Namespace(run=run))

    def make_legacy_workbook(self, path, state, version, old_status=None):
        # Form the pre-upgrade schema independently of the current generator.
        with xlsxwriter.Workbook(path) as book:
            fs = formats(book)
            summary = book.add_worksheet('统计总览')
            screen = book.add_worksheet('截图订单明细')
            invoice = book.add_worksheet('标准发票明细')
            invoice_layout = version == 5
            rows = ([*range(10, 17), *range(19, 26), *range(28, 48), 50] if invoice_layout else
                    [10, 11, 12, 15, 16, 17, 18, *range(21, 41 if version >= 2 else 36)])
            for row in rows:
                summary.write_formula(row - 1, 2, '=C12+C20' if row == 50 else '=0')
            if invoice_layout:
                summary.write('B50', '全部金额')
            if version >= 2:
                counts = file_counts(state['files'])
                for row, (key, label) in enumerate(FILE_METRICS, 43 if invoice_layout else 36):
                    summary.write(row - 1, 1, label)
                    summary.write_formula(row - 1, 2, '=0', None, counts[key])
            for ws, kind, headers, visible, table in [
                (screen, 'screenshot', screenshot_headers(version), 14 if version >= 3 else 12, 'ScreenshotRows'),
                (invoice, 'invoice', invoice_headers(version), 11 if invoice_layout else 9, 'InvoiceRows'),
            ]:
                files = [entry for entry in state['files'] if entry.get('kind') == kind]
                detail_sheet(ws, headers, [20] * visible, files, table, 2, fs, {}, {})
                cols = {name: index for index, name in enumerate(headers)}
                ws.conditional_format('A2:A20', {'type': 'formula', 'criteria': '=FALSE', 'format': fs['edit']})
                if kind == 'screenshot':
                    col = cols['替票状态']
                    ws.data_validation(1, col, 20, col, {'validate': 'list', 'source': ['需要替票', '待确认', '无需替票']})
                for row, entry in enumerate(files, 1):
                    if kind == 'screenshot':
                        order = entry['orders'][0]
                        data = {'记录编号': entry['id'].replace('SRC-', 'IMG-') + '-01',
                                '订单拆分状态': '正常', '统计计入': '是', '店铺名称': order.get('merchant'),
                                '替票状态': old_status,
                                '实际支付金额': float(order['amount']) if order['amount'] is not None else None,
                                '初始金额': float(order['amount']) if order['amount'] is not None else None}
                    else:
                        data = {'记录编号': entry['id'].replace('SRC-', 'INV-'), '发票号码': entry['number'],
                                '项目名称': entry['items'][0], '初始项目': entry['items'][0],
                                '初始号码': entry['number'], '价税合计（小写）': 5, '初始合计': 5}
                    for name, value in data.items():
                        if name in cols:
                            ws.write(row, cols[name], value, fs['detail_text'])
                    if kind == 'invoice' and invoice_layout:
                        ws.insert_checkbox(row, cols['是否为替票'], not row % 3)
                        ws.write_boolean(row, cols['初始是否为替票'], False)
                        ws.write(row, cols['来源匹配键'], source_key(entry))
                        ws.write_formula(row, cols['统计计入'], '="待核实"', None, ('是', '否', '待核实')[(row - 1) % 3])
                        ws.write_comment(row, cols['是否为替票'], '旧版替票说明')
                    link(ws, row, cols['源文件'], entry.get('evidence'), fs)
            if version >= 2:
                ws = book.add_worksheet('待分类文件')
                unclassified_sheet(ws, [entry for entry in state['files'] if entry.get('kind') == 'unclassified'], fs)

    def test_old_preview_can_still_be_finalized_without_rewriting(self):
        for version in (1, 2, 3):
            with self.subTest(version=version):
                run, _, _ = self.prepare_mixed({'one.png': b'old screenshot'}, {'one.png': 'screenshot'},
                    {'one.png': {'platform': '演示', 'orders': [{'amount': '5', 'merchant': '示例服务'}]}},
                    f'legacy-{version}')
                initial = preview(Namespace(run=run, parsed=run / 'parsed.json'))
                workbook = Path(initial['workbook'])
                state = read_json(run / 'result.json')
                state['layout_version'] = version
                self.make_legacy_workbook(workbook, state, version)
                save_json(run / 'result.json', state)
                original = workbook.read_bytes()
                initial.pop('nonstandard_rows')
                self.assertEqual(verify(Namespace(run=run)), initial)
                final = finish(Namespace(run=run))
                self.assertEqual(verify(Namespace(run=run)), final)
                self.assertEqual(workbook.read_bytes(), original)

    def test_legacy_v8_five_sheet_layout_with_no_nonstandard_rows(self):
        from workbook import BUSINESS_LAYOUT, REVIEW_V1_2_LAYOUT

        files = {'order.png': b'screenshot', 'unknown.jpg': b'unclassified'}
        kinds = {'order.png': 'screenshot', 'unknown.jpg': 'unclassified'}
        parsed = {'order.png': {'platform': '演示', 'orders': [{'amount': '5'}]}}
        run, _, _ = self.prepare_mixed(files, kinds, parsed)
        with (patch('invoice.EVIDENCE_DIRECTORY', '证据文件'),
              patch('workbook.BUSINESS_REVIEW_LAYOUT', BUSINESS_LAYOUT),
              patch('workbook.has_review_columns', return_value=False)):
            result = preview(Namespace(run=run, parsed=run / 'parsed.json'))
        workbook = Path(result['workbook'])
        original = workbook.read_bytes()
        state_path = run / 'result.json'
        state = read_json(state_path)
        state['layout_version'] = REVIEW_V1_2_LAYOUT
        del state['evidence_dir']
        save_json(state_path, state)

        final = finish(Namespace(run=run))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertEqual(final['nonstandard_rows'], 0)
        self.assertNotIn('review_workbench', final)
        self.assertEqual(workbook.read_bytes(), original)

    def test_legacy_inclusion_is_ignored_and_manual_fields_are_migrated(self):
        files = dict.fromkeys(('a.pdf', 'b.pdf', 'c.pdf', 's.png'), b'synthetic')
        kinds = {name: 'screenshot' if name.endswith('.png') else 'invoice' for name in files}
        parsed = {name: {'number': name[0], 'items': ['旧项目'], 'amount': '5'}
                  for name in files if name.endswith('.pdf')}
        parsed['s.png'] = {'platform': '演示', 'orders': [{'amount': '2'}]}
        run, _, _ = self.prepare_mixed(files, kinds, parsed)
        initial = preview(Namespace(run=run, parsed=run / 'parsed.json'))
        old = Path(initial['workbook'])
        state = read_json(run / 'result.json')
        for state_name in (None, '无需替票'):
            with self.subTest(state=state_name):
                self.make_legacy_workbook(old, state, 5, state_name)
                rerun, _, _ = self.prepare_mixed(files, kinds, parsed, f'upgrade-{state_name}')
                result = preview(Namespace(run=rerun, parsed=rerun / 'parsed.json', previous_workbook=old))
                rows = self.sheet_values(result['workbook'], 3)
                self.assertEqual([rows[f'A{i}'] for i in range(2, 5)], ['1', '1', '1'])
                self.assertEqual([rows[f'H{i}'] for i in range(2, 5)], ['0', '0', '1'])
                self.assertEqual([rows[f'J{i}'] for i in range(2, 5)], [None, None, None])
                self.assertEqual([rows[f'E{i}'] for i in range(2, 5)], ['待判断'] * 3)
                self.assertEqual(self.sheet_values(result['workbook'], 2)['K2'], state_name or '需要替票')
                with ZipFile(result['workbook']) as archive:
                    self.assertTrue(any('旧版替票说明'.encode() in archive.read(name)
                                        for name in archive.namelist() if name.startswith('xl/comments')))

    def test_detail_shape_colors_and_form_controls(self):
        run, _, _ = self.prepare_mixed({'a.png': b'two', 'a.pdf': b'invoice'},
            {'a.png': 'screenshot', 'a.pdf': 'invoice'},
            {'a.png': {'platform': '演示', 'orders': [{'amount': '1'}, {'amount': '2'}]},
             'a.pdf': {'number': '001', 'items': ['项目'], 'amount': '5'}})
        initial = preview(Namespace(run=run, parsed=run / 'parsed.json'))
        workbook = initial['workbook']
        rows = self.sheet_values(workbook, 2)
        self.assertEqual([rows[col + '1'] for col in 'ABCDEFGHIJKLMNO'],
                         ['是否计入', '店铺名称', '商品名称', '业务类型', '记录编号', '来源文件编号', '平台名称',
                          '订单拆分状态', '实际支付金额', '金额识别状态', '替票状态', '重复标识', '备注', '源文件',
                          '人工审核情况'])
        self.assertEqual((rows['D2'], rows['D3']), ('待判断', '待判断'))
        self.assertEqual((rows['K2'], rows['K3']), ('需要替票', '需要替票'))
        self.assertEqual((rows['M2'], rows['M3']), (None, None))
        with ZipFile(workbook) as archive:
            styles = ElementTree.fromstring(archive.read('xl/styles.xml'))
            dxfs = styles.find(f'{MAIN_NS}dxfs')
            for number, visible in [(2, 15), (3, 12)]:
                doc = ElementTree.fromstring(archive.read(f'xl/worksheets/sheet{number}.xml'))
                pane = doc.find(f'.//{MAIN_NS}pane')
                self.assertEqual((pane.get('xSplit'), pane.get('ySplit')), ('1', '1'))
                self.assertEqual(doc.find(f'.//{MAIN_NS}col[@hidden="1"]').get('min'), str(visible + 1))
                checkbox = doc.find(f'.//{MAIN_NS}c[@r="A2"]')
                self.assertEqual(checkbox.get('t'), 'b')
                controls = self.form_controls(archive, number)
                self.assertEqual(set(controls), {'A2', 'A3'} if number == 2 else {'A2', 'H2'})
                self.assertNotEqual(controls['A2'], 'A2')
                linked = doc.find(f'.//{MAIN_NS}c[@r="{controls["A2"]}"]')
                self.assertEqual(linked.get('t'), 'b')
                self.assertIsNone(linked.find(f'{MAIN_NS}f'))
                rules = list(doc.iter(f'{MAIN_NS}cfRule'))
                grays = [rule for rule in rules if '$A2=FALSE' in rule.findtext(f'{MAIN_NS}formula')]
                for gray in grays:
                    self.assertEqual(dxfs[int(gray.get('dxfId'))].find(f'.//{MAIN_NS}bgColor').get('rgb'), 'FFEEF0F2')
                if number == 2:
                    yellow = next(rule for rule in rules if 'EXACT($K2,$U2)' in rule.findtext(f'{MAIN_NS}formula'))
                    for state, color in [('需要替票', 'FFFCE4D6'), ('待确认', 'FFDDEBF7'), ('无需替票', 'FFE2F0D9')]:
                        rule = next(rule for rule in rules if rule.findtext(f'{MAIN_NS}formula') == f'$K2="{state}"')
                        self.assertEqual(dxfs[int(rule.get('dxfId'))].find(f'.//{MAIN_NS}bgColor').get('rgb'), color)
                        self.assertLess(int(yellow.get('priority')), int(rule.get('priority')))
                        self.assertLess(int(rule.get('priority')), min(int(gray.get('priority')) for gray in grays))
                        self.assertEqual(rule.get('stopIfTrue'), '1')

    def test_finish_rejects_obsolete_decision_argument(self):
        result = subprocess.run([sys.executable, '-B', str(SCRIPTS / 'invoice.py'), 'finish', '--run',
                                 str(self.root), '--decision', 'deduplicate'], capture_output=True)
        self.assertEqual(result.returncode, 2)
        self.assertIn(b'unrecognized arguments', result.stderr)


if __name__ == '__main__':
    unittest.main()
