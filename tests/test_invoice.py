from argparse import Namespace
from io import BytesIO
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

from invoice import MAIN_NS, checkbox_styles, digest, finish, prepare, preview, read_json, save_json, scan, verify
from workbook import write_workbook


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

    def prepare_preview(self, name, output_parent=None):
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
        initial = preview(Namespace(run=run, parsed=run / 'parsed.json'))
        self.assertEqual(len(initial['duplicate_groups']), 4)
        self.assertEqual(sum(bool(group['conflict_reasons'])
                             for group in initial['duplicate_groups']), 2)
        self.assertEqual(initial['source_count'], 10)
        self.assertEqual(initial['counted_orders'], 2)
        self.assertEqual(initial['amounts_to_review'], 1)
        self.assertEqual(initial['unique_invoice_numbers'], 1)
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

    def test_keep_and_deduplicate(self):
        for decision, expected in [('keep', (7, 4, 9)), ('deduplicate', (5, 3, 7))]:
            with self.subTest(decision=decision):
                run = self.prepare_preview(decision)
                finish(Namespace(run=run, decision=decision))
                result = verify(Namespace(run=run))
                self.assertEqual(result['counted_orders'], 2)
                self.assertEqual(result['unique_invoice_numbers'], 1)
                copies = sum(entry['evidence'] is not None for entry in result['files'])
                self.assertEqual((result['screenshot_rows'], result['invoice_rows'], copies), expected)
                with ZipFile(result['workbook']) as workbook:
                    screenshot_links = workbook.read('xl/worksheets/_rels/sheet2.xml.rels').decode()
                    invoice_links = workbook.read('xl/worksheets/_rels/sheet3.xml.rels').decode()
                    self.assertIn(r'证据文件\图片截图\演示平台_001.png', screenshot_links)
                    self.assertIn('duplicate%20%231.pdf', invoice_links)
                self.assert_originals_unchanged()

    def test_missing_representative_preserves_other_copy(self):
        run = self.prepare_preview('missing')
        result = read_json(run / 'result.json')
        entry = next(item for item in result['files'] if item['path'] == 'a.png')
        (Path(result['output']) / entry['evidence']).unlink()
        final = finish(Namespace(run=run, decision='deduplicate'))
        self.assertTrue(any(group.get('deduplication_issue') for group in final['duplicate_groups']))
        self.assertEqual(final['screenshot_rows'], 7)
        self.assertTrue(next(item for item in final['files'] if item['source'] == 'b.png')['evidence'])
        verify(Namespace(run=run))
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
        final = finish(Namespace(run=run, decision='keep'))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertEqual(final['screenshot_rows'], 2)
        self.assertEqual(final['counted_orders'], 2)
        self.assertEqual(final['amounts_to_review'], 1)
        rows = self.sheet_values(final['workbook'], 2)
        self.assertNotEqual(rows['C2'], rows['C3'])
        self.assertEqual(rows['D2'], rows['D3'])
        self.assertEqual((rows['F2'], rows['F3']), ('正常', '正常'))
        self.assertEqual((rows['G2'], rows['H2']), ('38.5', '识别正常'))
        self.assertEqual((rows.get('G3'), rows['H3']), (None, '待人工核实'))
        self.assertEqual(rows['N2'], rows['N3'])
        self.assertEqual((rows['A1'], rows['B1']), ('店铺名称', '商品名称'))
        self.assertEqual((rows['A2'], rows['B2']), ('示例店铺', '文件夹\n笔记本'))
        self.assertEqual((rows.get('A3'), rows.get('B3')), (None, None))
        with ZipFile(final['workbook']) as workbook:
            sheet = workbook.read('xl/worksheets/sheet2.xml')
            self.assertIn(b'$E2&lt;&gt;$O2', sheet)
            self.assertIn(b'ISNUMBER($G2)', sheet)
            self.assertIn(b'ISNUMBER($P2)', sheet)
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
        final = finish(Namespace(run=run, decision='keep'))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertEqual(final['screenshot_rows'], 3)
        self.assertEqual(final['counted_orders'], 1)
        self.assertEqual(final['parse_failed_screenshots'], 0)
        rows = self.sheet_values(final['workbook'], 2)
        self.assertEqual((rows['E2'], rows['F2'], rows['G2']), ('待识别平台', '正常', '8'))
        self.assertEqual(rows['D2'], rows['D3'])
        self.assertEqual(rows['N2'], rows['N3'])
        self.assertEqual(rows['E4'], '演示平台')
        for row in (3, 4):
            self.assertEqual(rows[f'F{row}'], '待人工拆分')
            self.assertIsNone(rows.get(f'G{row}'))
            self.assertEqual(rows[f'H{row}'], '不适用')
            self.assertEqual(rows[f'M{row}'], '否')
            self.assertEqual((rows.get(f'A{row}'), rows.get(f'B{row}')), (None, None))
        root = Path(final['workbook']).parent
        for item in final['files']:
            self.assertEqual((root / item['evidence']).read_bytes(), files[item['source']])

    def test_partial_screenshot_duplicate_keeps_platform_and_blocks_deduplication(self):
        files = dict.fromkeys(('first.png', 'second.png'), b'identical partial screenshots')
        record = {'platform': '演示平台', 'orders': [{'amount': '5.00', 'boundary': '20-90'}, None]}
        run, source, _ = self.prepare_mixed(files, dict.fromkeys(files, 'screenshot'),
                                            dict.fromkeys(files, record))
        preview(Namespace(run=run, parsed=run / 'parsed.json'))
        final = finish(Namespace(run=run, decision='deduplicate'))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertEqual(final['parse_failed_screenshots'], 0)
        self.assertEqual(final['screenshot_rows'], 4)
        self.assertEqual(final['counted_orders'], 0)
        group, = final['duplicate_groups']
        self.assertIn('组内截图无法确认订单拆分，待人工核实', group['conflict_reasons'])
        self.assertIsNone(group['representative'])
        self.assertEqual(group['removed_evidence'], 0)
        rows = self.sheet_values(final['workbook'], 2)
        self.assertTrue(all(rows[f'E{row}'] == '演示平台' for row in range(2, 6)))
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
        final = finish(Namespace(run=run, decision='keep'))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertEqual(initial['screenshot_rows'], 5)
        self.assertEqual(final['counted_orders'], 3)
        self.assertEqual(final['parse_failed_screenshots'], 2)
        self.assertEqual(final['parse_failed_invoices'], 5)
        self.assertEqual(final['unique_invoice_numbers'], 1)
        rows = self.sheet_values(final['workbook'], 2)
        self.assertEqual(list(rows.values()).count('待人工拆分'), 2)
        self.assertIn('2', rows.values())
        self.assertIn('3', rows.values())
        self.assertEqual((rows['A6'], rows['B6']), ('演示店铺', '白纸'))
        self.assertEqual(self.sheet_values(final['workbook'], 3)['B4'], '00003')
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
        final = finish(Namespace(run=run, decision='deduplicate'))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertEqual(final['unclassified_files'], 3)
        self.assertEqual(final['unsupported_files'], 1)
        self.assertEqual(final['counted_orders'], 1)
        self.assertEqual(final['invoice_rows'], 0)
        self.assertEqual(final['duplicate_groups'], [])
        root = Path(final['workbook']).parent
        for item in final['files']:
            if item['source'] in ('receipt.png', 'other.txt'):
                continue
            name = Path(item['source']).name
            self.assertEqual(item['evidence'], f"证据文件/待分类/{item['id']}/{name}")
            self.assertEqual((root / item['evidence']).read_bytes(), files[item['source']])
        self.assertEqual(self.sheet_values(final['workbook'], 4)['B1'], '原始文件名')
        self.assertEqual(self.sheet_values(final['workbook'], 4)['B2'], 'same.png')
        self.assertEqual(self.sheet_values(final['workbook'], 4)['B3'], 'same.png')
        summary = self.sheet_values(final['workbook'], 1)
        self.assertEqual([summary[f'C{row}'] for row in range(43, 48)], ['3', '0', '0', '1', '0'])
        with ZipFile(final['workbook']) as workbook:
            self.assertIn('证据文件\\待分类\\SRC-001\\same.png'.encode(),
                          workbook.read('xl/worksheets/_rels/sheet4.xml.rels'))
            self.assertIn(b'FFD5DEE8', workbook.read('xl/styles.xml'))
            self.assertIn(b'FFFFF2CC', workbook.read('xl/styles.xml'))
            self.assertIn(b'FFFCE8D5', workbook.read('xl/styles.xml'))
            self.assertIn(b'dataValidation', workbook.read('xl/worksheets/sheet2.xml'))
            self.assertIn(b'conditionalFormatting', workbook.read('xl/worksheets/sheet3.xml'))
        self.assertEqual({name: (source / name).read_bytes() for name in files}, files)

    def test_flight_itineraries_share_standard_invoice_layout(self):
        itinerary = {'number': '00700000000000000021',
                     'items': ['甲机场 → 乙机场 → 丙机场'], 'amount': '342.75'}
        parsed = {
            'a-ordinary.pdf': {'number': '00064', 'items': ['文具', '办公耗材'], 'amount': '48.30'},
            'b-itinerary.pdf': itinerary,
            'c-itinerary-copy.pdf': itinerary,
            'd-unclear.pdf': {'number': None, 'items': ['乙机场 → 甲机场'],
                              'amount': None, 'reason': '仅能确认起终点'},
        }
        files = {name: f'synthetic file {name}'.encode() for name in parsed}
        run, _, _ = self.prepare_mixed(files, dict.fromkeys(files, 'invoice'), parsed)
        preview(Namespace(run=run, parsed=run / 'parsed.json'))
        final = finish(Namespace(run=run, decision='keep'))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertEqual(final['invoice_rows'], 4)
        self.assertEqual(final['unique_invoice_numbers'], 2)
        group, = final['duplicate_groups']
        self.assertEqual(group['sources'], ['b-itinerary.pdf', 'c-itinerary-copy.pdf'])
        self.assertEqual(group['conflict_reasons'], [])
        rows = self.sheet_values(final['workbook'], 3)
        self.assertEqual((rows['B1'], rows['C1'], rows['D1']),
                         ('发票号码', '项目名称', '价税合计（小写）'))
        self.assertEqual((rows['B2'], rows['C2']), ('00064', '文具\n办公耗材'))
        self.assertEqual((rows['B3'], rows['C3'], rows['D3'], rows['E3']),
                         (itinerary['number'], itinerary['items'][0], '342.75', '正常'))
        self.assertEqual((rows.get('B5'), rows.get('D5'), rows['E5'], rows['G5']),
                         (None, None, '待人工核实', '待判断'))
        root = Path(final['workbook']).parent
        for item in final['files']:
            self.assertEqual(item['evidence'], f"证据文件/标准发票/{item['source']}")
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
        final = finish(Namespace(run=run, decision='deduplicate'))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertEqual(len(final['duplicate_groups']), 1)
        group = final['duplicate_groups'][0]
        self.assertIn('解析失败', ' '.join(group['conflict_reasons']))
        self.assertIsNone(group['representative'])
        self.assertEqual(group['removed_evidence'], 0)
        self.assertEqual(final['counted_orders'], 0)
        self.assertEqual(final['unique_invoice_numbers'], 0)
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
        final = finish(Namespace(run=run, decision='keep'))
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
        final = finish(Namespace(run=run, decision='keep'))
        self.assertEqual(verify(Namespace(run=run)), final)
        rows = self.sheet_values(workbook, 3)
        self.assertEqual([rows[col + '1'] for col in 'ABCDEFGHIJK'],
                         ['记录编号', '发票号码', '项目名称', '价税合计（小写）', '解析状态',
                          '是否为替票', '是否重复', '重复组编号', '重复处理结果', '统计计入', '源文件'])
        self.assertEqual(rows['O1'], '归档时重复组')
        with ZipFile(workbook) as archive:
            styles = checkbox_styles(archive)
            ws = ElementTree.fromstring(archive.read('xl/worksheets/sheet3.xml'))
            cells = {cell.attrib['r']: cell for cell in ws.iter(f'{MAIN_NS}c')}
            sheet_styles = ElementTree.fromstring(archive.read('xl/styles.xml'))
            formats = sheet_styles.find(f'{MAIN_NS}cellXfs')
            checkbox_format = formats[int(cells['F2'].get('s'))]
            border = sheet_styles.find(f'{MAIN_NS}borders')[int(checkbox_format.get('borderId'))]
            self.assertEqual(border.find(f'{MAIN_NS}right/{MAIN_NS}color').get('rgb'), 'FFD5DEE8')
            self.assertIn(b'FFFFF2CC', archive.read('xl/styles.xml'))
            self.assertIn(b'TableStyleMedium2', archive.read('xl/tables/table2.xml'))
            self.assertIn(b'showRowStripes="1"', archive.read('xl/tables/table2.xml'))
            self.assertNotIn('xl/comments1.xml', archive.namelist())
            for index, entry in enumerate(state['files'], 2):
                self.assertEqual(rows[f'F{index}'], str(int(expected[entry['path']])))
                self.assertEqual(rows[f'Q{index}'], rows[f'F{index}'])
                self.assertEqual(cells[f'F{index}'].get('t'), 'b')
                self.assertIn(cells[f'F{index}'].get('s'), styles)
                self.assertEqual(rows[f'J{index}'], '是')
                self.assertIsNone(cells[f'F{index}'].find(f'{MAIN_NS}f'))
        self.assertEqual({name: (source / name).read_bytes() for name in files}, files)

    def test_checkbox_edits_and_notes_survive_rerun_by_source_identity(self):
        files = {'a-替票.pdf': b'original a', 'b.pdf': b'original b', 'changed.pdf': b'old original'}
        record = {'items': ['示例'], 'amount': '20.00'}
        parsed = {name: {**record, 'number': str(index)} for index, name in enumerate(files, 1)}
        run, _, _ = self.prepare_mixed(files, dict.fromkeys(files, 'invoice'), parsed)
        initial = preview(Namespace(run=run, parsed=run / 'parsed.json'))
        finish(Namespace(run=run, decision='keep'))
        workbook = Path(initial['workbook'])
        # Start with an existing Notes part, then simulate saving toggled Boolean cells.
        state = read_json(run / 'result.json')
        state['files'][0]['replacement_edit'] = {'value': True, 'note': '确认以用户判断为准'}
        write_workbook(workbook, state)
        original = workbook.read_bytes()
        with ZipFile(BytesIO(original)) as before, ZipFile(workbook, 'w') as after:
            for part in before.namelist():
                data = before.read(part)
                if part == 'xl/worksheets/sheet3.xml':
                    for index, checked in [(2, '0'), (3, '1'), (4, '1')]:
                        data, matched = re.subn(rb'(<c r="F' + str(index).encode()
                                               + rb'" s="\d+" t="b"><v>)[01](</v></c>)',
                                               rb'\g<1>' + checked.encode() + rb'\2', data)
                        self.assertEqual(matched, 1)
                after.writestr(part, data)
        saved = workbook.read_bytes()
        files = {'0-新替票.pdf': b'new', **files, 'changed.pdf': b'changed content'}
        # New file sorts first, so stable matching cannot be based on the source ID or row number.
        parsed = {name: {**record, 'number': str(index)} for index, name in enumerate(files, 1)}
        rerun, _, _ = self.prepare_mixed(files, dict.fromkeys(files, 'invoice'), parsed, 'retry')
        preview(Namespace(run=rerun, parsed=rerun / 'parsed.json', previous_workbook=workbook))
        final = finish(Namespace(run=rerun, decision='keep'))
        self.assertEqual(verify(Namespace(run=rerun)), final)
        rows = self.sheet_values(final['workbook'], 3)
        self.assertEqual([rows[f'F{i}'] for i in range(2, 6)], ['1', '0', '1', '0'])
        self.assertEqual([rows[f'Q{i}'] for i in range(2, 6)], ['1', '1', '0', '0'])
        self.assertEqual(workbook.read_bytes(), saved)
        with ZipFile(final['workbook']) as archive:
            notes = ElementTree.fromstring(archive.read('xl/comments1.xml'))
            notes = {cell.get('ref'): ''.join(text.text for text in cell.iter(f'{MAIN_NS}t'))
                     for cell in notes.iter(f'{MAIN_NS}comment')}
            self.assertEqual(notes['F3'], '确认以用户判断为准')
            self.assertIn('已保留该选择', notes['F4'])
            self.assertNotIn('F2', notes)
            self.assertNotIn('F5', notes)
            sheet = archive.read('xl/worksheets/sheet3.xml').decode()
            self.assertIn('AND($A2&lt;&gt;"",$F2&lt;&gt;$Q2)', sheet)

    def test_invoice_summary_includes_only_confirmed_representatives(self):
        invoice_records = {
            'a替票.pdf': ('0001', '10.50', '样例'),
            'b-copy.pdf': ('0001', '10.50', '样例'),
            'c-ordinary.pdf': ('0002', '20', '样例'),
            'd-missing替票.pdf': ('0003', None, '样例'),
            'e-conflict.pdf': ('0004', '200', '样例'),
            'f-conflict替票.pdf': ('0004', '300', '其他样例'),
            'g-no-number.pdf': (None, '500', '样例'),
        }
        for label, with_images, with_invoices in [('invoices', False, True),
                                                  ('images', True, False), ('both', True, True)]:
            with self.subTest(label=label):
                files, kinds, parsed = {}, {}, {}
                if with_invoices:
                    for name, (number, amount, item) in invoice_records.items():
                        files[name] = name.encode()
                        kinds[name] = 'invoice'
                        parsed[name] = {'number': number, 'items': [item], 'amount': amount}
                if with_images:
                    files['orders.png'] = b'four order cards for formula verification'
                    kinds['orders.png'] = 'screenshot'
                    parsed['orders.png'] = {'platform': '样例', 'orders': [
                        {'amount': str(amount)} for amount in (7, 8, 9, 10)]}
                run, _, _ = self.prepare_mixed(files, kinds, parsed, label)
                initial = preview(Namespace(run=run, parsed=run / 'parsed.json'))
                values = self.sheet_values(initial['workbook'], 1)
                expected = (3, 30.50, 2, 10.50, 1, 20, 1) if with_invoices else (0,) * 7
                self.assertEqual(initial['unique_invoice_numbers'], expected[0])
                self.assertEqual(tuple(float(values[f'C{i}']) for i in range(19, 26)), expected)
                self.assertEqual(float(values['C50']), expected[1])
                self.assertEqual(float(values['C20']), float(values['C22']) + float(values['C24']))
                if with_invoices:
                    rows = self.sheet_values(initial['workbook'], 3)
                    self.assertEqual([rows[f'J{i}'] for i in range(2, 9)],
                                     ['是', '否', '是', '是', '待核实', '待核实', '待核实'])
                final = finish(Namespace(run=run, decision='deduplicate'))
                self.assertEqual(verify(Namespace(run=run)), final)
                final_values = self.sheet_values(final['workbook'], 1)
                self.assertEqual(tuple(float(final_values[f'C{i}']) for i in range(19, 26)), expected)
                with ZipFile(final['workbook']) as archive:
                    xml = ElementTree.fromstring(archive.read('xl/worksheets/sheet1.xml'))
                    formulas = {cell.get('r'): cell.findtext(f'{MAIN_NS}f') for cell in xml.iter(f'{MAIN_NS}c')}
                    self.assertEqual(formulas['C50'], 'C12+C20')
                    self.assertIn('ScreenshotRows[统计计入],"是",ScreenshotRows[替票状态],"无需替票"', formulas['C12'])
                    self.assertIn('InvoiceRows[统计计入],"是",InvoiceRows[是否为替票],TRUE', formulas['C22'])
                    self.assertIn('InvoiceRows[统计计入],"是",InvoiceRows[是否为替票],FALSE', formulas['C24'])
                    self.assertIn('fullCalcOnLoad="1"', archive.read('xl/workbook.xml').decode())

    def test_previous_three_sheet_preview_can_still_be_finalized(self):
        run, _, _ = self.prepare_mixed(
            {'old.pdf': b'synthetic'}, {'old.pdf': 'unclassified'}, {})
        initial = preview(Namespace(run=run, parsed=run / 'parsed.json'))
        workbook = Path(initial['workbook'])
        state = read_json(run / 'result.json')
        entry = state['files'][0]
        (workbook.parent / entry.pop('evidence')).unlink()
        write_workbook(workbook, {**state, 'layout_version': 1})
        state.pop('layout_version')
        state['workbook_sha256'] = digest(workbook)
        save_json(run / 'result.json', state)
        final = finish(Namespace(run=run, decision='keep'))
        self.assertEqual(verify(Namespace(run=run)), final)
        with ZipFile(workbook) as archive:
            self.assertNotIn('xl/worksheets/sheet4.xml', archive.namelist())

    def test_previous_four_sheet_preview_can_still_be_finalized(self):
        run, _, _ = self.prepare_mixed(
            {'one.png': b'old screenshot'}, {'one.png': 'screenshot'},
            {'one.png': {'platform': '演示平台', 'orders': [{'amount': '5.00'}]}},
        )
        initial = preview(Namespace(run=run, parsed=run / 'parsed.json'))
        workbook = Path(initial['workbook'])
        state = read_json(run / 'result.json')
        state['layout_version'] = 2
        order = state['files'][0]['orders'][0]
        order.pop('merchant')
        order.pop('products')
        write_workbook(workbook, state)
        state['workbook_sha256'] = digest(workbook)
        save_json(run / 'result.json', state)
        self.assertEqual(verify(Namespace(run=run)), initial)
        final = finish(Namespace(run=run, decision='keep'))
        self.assertEqual(verify(Namespace(run=run)), final)
        self.assertEqual(self.sheet_values(workbook, 2)['M1'], '初始平台')
        with ZipFile(workbook) as archive:
            self.assertIn('xl/worksheets/sheet4.xml', archive.namelist())

    def test_service_title_and_appended_name_layout(self):
        run, _, _ = self.prepare_mixed(
            {'service.png': b'order card with service heading only'}, {'service.png': 'screenshot'},
            {'service.png': {'platform': '演示平台', 'orders': [
                {'amount': None, 'merchant': '示例跑腿服务', 'products': None}]}},
        )
        initial = preview(Namespace(run=run, parsed=run / 'parsed.json'))
        workbook = Path(initial['workbook'])
        current_rows = self.sheet_values(workbook, 2)
        self.assertEqual((current_rows['A2'], current_rows.get('B2')), ('示例跑腿服务', None))
        self.assertEqual(current_rows['H2'], '待人工核实')
        state = read_json(run / 'result.json')
        state['layout_version'] = 3
        write_workbook(workbook, state)
        state['workbook_sha256'] = digest(workbook)
        save_json(run / 'result.json', state)
        final = finish(Namespace(run=run, decision='keep'))
        self.assertEqual(verify(Namespace(run=run)), final)
        previous_rows = self.sheet_values(workbook, 2)
        self.assertEqual((previous_rows['M2'], previous_rows.get('N2')), ('示例跑腿服务', None))


if __name__ == '__main__':
    unittest.main()
