from argparse import Namespace
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

SCRIPTS = Path(__file__).resolve().parents[1] / 'wly-invoice-organization' / 'scripts'
sys.path.insert(0, str(SCRIPTS))

from invoice import finish, prepare, preview, read_json, save_json, scan, verify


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


if __name__ == '__main__':
    unittest.main()
