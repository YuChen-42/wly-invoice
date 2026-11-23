from argparse import Namespace
from io import BytesIO
from pathlib import Path
import os
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from xml.etree import ElementTree
from zipfile import ZipFile

SCRIPTS = Path(__file__).resolve().parents[1] / 'wly-invoice-organization' / 'scripts'
sys.path.insert(0, str(SCRIPTS))

from invoice import digest, finish, prepare, preview, read_json, save_json, scan, verify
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
        self.assertEqual(initial['unique_invoice_numbers'], 2)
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
                self.assertEqual(result['unique_invoice_numbers'], 2)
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

    def prepare_mixed(self, files, kinds, parsed):
        source = self.root / 'mixed-input'
        source.mkdir()
        for name, data in files.items():
            path = source / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(data)
        run = self.root / 'mixed-run'
        manifest = scan(Namespace(input=source, run=run, output_parent=self.root / 'mixed-output'))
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
        self.assertEqual([summary[f'C{row}'] for row in range(36, 41)], ['3', '0', '0', '1', '0'])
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
        self.assertEqual((rows.get('B5'), rows.get('D5'), rows['E5'], rows['F5']),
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
