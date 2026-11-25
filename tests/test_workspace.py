import argparse
from io import BytesIO
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from PIL import Image


sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'wly-invoice-organization' / 'scripts'))
from incremental import Workbook
from invoice import digest, prepare, read_ofd, save_json
from review_workbench import read_preloaded
from workspace import (
    EVIDENCE, FULL, INCREMENTAL, OUTPUT, PROCESSED, REVIEW, RUN, WORKBOOK,
    begin_run, commit_run, workspace_for,
)


class ManagedWorkspaceTest(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name).resolve() / '共享'
        (self.root / '.venv').mkdir(parents=True)
        self.task = self.root / '报销任务'
        self.source = self.task / FULL
        self.incoming = self.task / INCREMENTAL
        self.output = self.task / OUTPUT
        self.run = self.task / RUN
        for path in (self.source, self.incoming, self.output):
            path.mkdir(parents=True)

    def image(self, path):
        path.parent.mkdir(parents=True, exist_ok=True)
        Image.new('RGB', (32, 32), color=(20, 80, 150)).save(path)

    def begin(self, mode='full', *, replace=False):
        return begin_run(argparse.Namespace(input=self.source if mode == 'full' else self.incoming,
                                            run=self.run, mode=mode, workspace_root=self.root,
                                            replace_full=replace))

    def parse(self, data, kinds):
        classification = self.run / 'classification.json'
        parsed = self.run / 'parsed.json'
        save_json(classification, kinds)
        prepare(argparse.Namespace(run=self.run, classification=classification))
        save_json(parsed, data)
        return argparse.Namespace(run=self.run, parsed=parsed)

    def test_append_keeps_history_and_only_archives_successful_inputs(self):
        original = self.source / '第一张.png'
        self.image(original)
        self.begin()
        full = self.parse({'SRC-001': {'platform': '淘宝', 'orders': [
            {'amount': '20', 'boundary': '20-50', 'merchant': '原店铺', 'business_type': '商品采购'},
            {'amount': None, 'boundary': '60-70', 'reason': '原金额不清'},
        ]}}, {'SRC-001': {'kind': 'screenshot'}})
        commit_run(full)
        master = self.output / WORKBOOK
        old_content = master.read_bytes()
        old = Workbook(old_content)
        old_page = read_preloaded(self.output / REVIEW / '发票审核.html')
        # Save a user change directly in the main workbook after the page was generated.
        from incremental import cell_value
        past = old.sheets['screenshot']
        cell_value(past.cells[past.columns['店铺名称'] + '2'], '用户修正', 'inlineStr')
        cell_value(past.cells[past.columns['人工审核情况'] + '2'], '修改后确认', 'inlineStr')
        past.cells[past.columns['店铺名称'] + '2'].set('s', past.cells['A1'].get('s'))
        master.write_bytes(old.package.write())
        backup_hash = digest(master)
        original.rename(original.with_suffix('.bak'))

        self.image(self.incoming / '嵌套' / '第二张.png')
        self.image(self.incoming / '坏.png')
        self.image(self.incoming / '票.png')
        self.image(self.incoming / PROCESSED / '历史.png')
        sources = self.begin('incremental')['files']
        self.assertEqual(len(sources), 3)
        ids = {entry['path']: entry['id'] for entry in sources}
        screen = ids['嵌套/第二张.png']
        inv = ids['票.png']
        broken = ids['坏.png']
        args = self.parse({
            screen: {'platform': '淘宝', 'orders': [
                {'amount': '20', 'boundary': '20-50', 'merchant': '原店铺'},
                {'amount': None, 'boundary': '60-70'},
            ]},
            inv: {'number': '000123', 'items': ['货物'], 'amount': '5.50'},
        }, {screen: {'kind': 'screenshot'}, inv: {'kind': 'invoice'}, broken: {'kind': 'screenshot'}})
        result = commit_run(args)
        self.assertEqual(digest(Path(result['backup'])), backup_hash)
        self.assertEqual(set(result['archived']), {'嵌套/第二张.png', '票.png'})
        self.assertTrue((self.incoming / '坏.png').is_file())
        self.assertTrue((self.incoming / PROCESSED / '历史.png').is_file())
        self.assertTrue(next((self.incoming / PROCESSED).glob('*/嵌套/第二张.png')).is_file())
        doc = Workbook(master.read_bytes())
        rows = doc.sheets['screenshot']
        self.assertEqual(rows.get(2, '店铺名称'), '用户修正')
        self.assertEqual(rows.get(2, '人工审核情况'), '修改后确认')
        self.assertEqual(rows.cells[rows.columns['店铺名称'] + '2'].get('s'), past.cells['B2'].get('s'))
        self.assertIsNone(rows.get(3, '实际支付金额'))
        self.assertEqual(len(rows.records), 5)
        self.assertTrue(rows.get(5, '重复标识').startswith('重复'))
        invoice = doc.sheets['invoice']
        self.assertEqual(invoice.get(2, '发票号码'), '000123')
        self.assertTrue((self.output / invoice.evidence(2)).is_file())
        self.assertEqual(doc.sheets['summary'].rows[18]['R'], '5.5')
        page = read_preloaded(self.output / REVIEW / '发票审核.html')
        self.assertEqual(len(page['records']), 6)
        self.assertIn(old_page['datasetId'], page['previousDatasets'])
        self.assertEqual(page['records'][0]['status'], '修改后确认')
        self.assertEqual(page['workbookName'], WORKBOOK)
        self.assertFalse(self.run.exists())

    def test_guardrails_and_protected_full_replacement(self):
        with self.assertRaisesRegex(ValueError, '缺少主工作簿'):
            self.begin('incremental')
        self.image(self.source / '唯一.png')
        self.begin()
        args = self.parse({}, {'SRC-001': {'kind': 'unclassified', 'reason': '测试无业务信息'}})
        first = commit_run(args)
        original = Path(first['workbook']).read_bytes()
        with self.assertRaisesRegex(ValueError, '重新|重做'):
            self.begin()
        with self.assertRaisesRegex(ValueError, '没有待处理文件'):
            self.begin('incremental')
        self.begin(replace=True)
        args = self.parse({'SRC-001': {'number': '000002', 'items': ['文具'], 'amount': 8}},
                          {'SRC-001': {'kind': 'invoice'}})
        replaced = commit_run(args)
        saved = Path(replaced['backup'])
        self.assertEqual((saved / WORKBOOK).read_bytes(), original)
        self.assertTrue((saved / REVIEW / '发票审核.html').is_file())
        self.assertTrue((saved / EVIDENCE / '待分类' / 'SRC-001' / '唯一.png').is_file())
        unrelated = self.root.parent / '杂项' / FULL
        unrelated.mkdir(parents=True)
        self.assertEqual(workspace_for(self.root, unrelated), ('initialize', None))
        with self.assertRaisesRegex(ValueError, '约定'):
            workspace_for(self.root.parent / '错误根目录', self.source)

    def test_legacy_folder_names_keep_using_existing_result(self):
        self.source = self.source.rename(self.task / 'B')
        self.output = self.output.rename(self.task / 'B_整理结果')
        self.image(self.source / '第一张.png')
        self.assertEqual(Path(self.begin()['output']), self.output)
        first = commit_run(self.parse({
            'SRC-001': {'number': '101', 'items': ['材料'], 'amount': 20},
        }, {'SRC-001': {'kind': 'invoice'}}))
        master = self.output / WORKBOOK
        self.assertEqual(Path(first['workbook']), master)

        self.image(self.incoming / '第二张.png')
        manifest = self.begin('incremental')
        self.assertEqual(Path(manifest['output']), self.output)
        identity = manifest['files'][0]['id']
        result = commit_run(self.parse({
            identity: {'number': '102', 'items': ['材料'], 'amount': 30},
        }, {identity: {'kind': 'invoice'}}))
        self.assertEqual(Path(result['workbook']), master)
        self.assertEqual(len(Workbook(master.read_bytes()).sheets['invoice'].records), 2)
        self.assertFalse((self.task / '整理结果').exists())

        (self.task / '原始材料').mkdir()
        with self.assertRaisesRegex(ValueError, '无法确定增量补录'):
            self.begin('incremental')

    def test_ofd_page_text_order(self):
        path = self.source / '测试.ofd'
        with ZipFile(path, 'w') as archive:
            archive.writestr('OFD.xml', '<OFD><DocBody><DocRoot>Doc_0/Document.xml</DocRoot></DocBody></OFD>')
            archive.writestr('Doc_0/Document.xml', '<Document><Pages><Page BaseLoc="Pages/P1.xml"/>'
                             '<Page BaseLoc="Pages/P0.xml"/></Pages></Document>')
            for index in (0, 1):
                archive.writestr(f'Doc_0/Pages/P{index}.xml',
                                 f'<Page><TextObject><TextCode>票面{index}</TextCode></TextObject></Page>')
        self.assertEqual(read_ofd(path), {'pages': ['票面1', '票面0']})
        self.begin()
        args = self.parse({'SRC-001': {'number': '0045', 'items': ['电子发票'], 'amount': 18}},
                          {'SRC-001': {'kind': 'invoice'}})
        result = commit_run(args)
        self.assertEqual(result['invoice_rows'], 1)
        self.assertEqual(digest(self.output / result['files'][0]['evidence']), digest(path))

    def test_ofd_raster_source_can_be_read_without_an_installed_viewer(self):
        path = self.source / '扫描.ofd'
        data = BytesIO()
        Image.new('RGB', (16, 32), color='white').save(data, format='PNG')
        with ZipFile(path, 'w') as archive:
            archive.writestr('OFD.xml', '<OFD><DocBody><DocRoot>Doc/Document.xml</DocRoot></DocBody></OFD>')
            archive.writestr('Doc/Document.xml', '<Document><CommonData><DocumentRes>DocumentRes.xml</DocumentRes>'
                             '</CommonData><Pages><Page BaseLoc="Page.xml"/></Pages></Document>')
            archive.writestr('Doc/DocumentRes.xml', '<Res BaseLoc="Res"><MultiMedias><MultiMedia ID="4" Type="Image">'
                             '<MediaFile>scan.png</MediaFile></MultiMedia></MultiMedias></Res>')
            archive.writestr('Doc/Res/scan.png', data.getvalue())
            archive.writestr('Doc/Page.xml', '<Page><Content><Layer><ImageObject ResourceID="4"/></Layer></Content></Page>')
        images = read_ofd(path, self.root / '页图')
        self.assertEqual(images['pages'], [''])
        with Image.open(images['images'][0][0]) as bitmap:
            self.assertEqual(bitmap.size, (16, 32))

    def test_locked_workbook_preserves_main_and_retries_staged_commit(self):
        from workspace import upload_file

        self.image(self.source / '一张.png')
        self.begin()
        commit_run(self.parse({}, {'SRC-001': {'kind': 'unclassified'}}))
        master = self.output / WORKBOOK
        previous = digest(master)
        self.image(self.incoming / '另一张.png')
        identity = self.begin('incremental')['files'][0]['id']
        args = self.parse({identity: {'number': '0002', 'items': ['文具'], 'amount': 8}},
                          {identity: {'kind': 'invoice'}})

        def locked(source, destination, **options):
            if destination == master:
                raise PermissionError('Excel 文件锁')
            upload_file(source, destination, **options)

        with patch('workspace.upload_file', side_effect=locked):
            with self.assertRaisesRegex(PermissionError, 'Excel 文件锁'):
                commit_run(args)
        self.assertEqual(digest(master), previous)
        self.assertTrue((self.incoming / '另一张.png').is_file())
        self.assertEqual(self.begin('incremental')['stage'], 'commit')
        page = self.output / REVIEW / '发票审核.html'

        def locked_page(source, destination, **options):
            if destination == page:
                raise PermissionError('审核页文件锁')
            upload_file(source, destination, **options)

        with patch('workspace.upload_file', side_effect=locked_page):
            with self.assertRaisesRegex(PermissionError, '审核页文件锁'):
                commit_run(args)
        self.assertTrue((self.incoming / '另一张.png').is_file())
        self.assertNotEqual(digest(master), previous)
        result = commit_run(args)
        self.assertEqual(result['archived'], ['另一张.png'])
        self.assertEqual(digest(Path(result['backup'])), previous)
        self.assertEqual(len(Workbook(master.read_bytes()).sheets['invoice'].records), 1)
