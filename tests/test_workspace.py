import argparse
from io import BytesIO
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree as XML
from PIL import Image


sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'wly-invoice-organization' / 'scripts'))
from invoice import MAIN_NS, digest, prepare, read_json, read_ofd, save_json
from invoice_data import SNAPSHOT, read_snapshot
from review_workbench import read_preloaded
from workbook_history import Workbook
from workspace import (
    EVIDENCE, FULL, INCREMENTAL, INCREMENTAL_RUN, OUTPUT, PROCESSED, REVIEW, RUN, WORKBOOK,
    begin_run, commit_run, start, workspace_for,
)


def cell_value(cell, value, kind):
    cell.set('t', kind)
    for old in cell.findall(MAIN_NS + 'v') + cell.findall(MAIN_NS + 'is'):
        cell.remove(old)
    if kind == 'inlineStr':
        node = XML.SubElement(XML.SubElement(cell, MAIN_NS + 'is'), MAIN_NS + 't')
    else:
        node = XML.SubElement(cell, MAIN_NS + 'v')
    node.text = value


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

    def begin(self, mode='full', *, replace=False, restart=False):
        self.run = self.task / (RUN if mode == 'full' else INCREMENTAL_RUN)
        return begin_run(argparse.Namespace(input=self.source if mode == 'full' else self.incoming,
                                            run=self.run, mode=mode, workspace_root=self.root,
                                            replace_full=replace, restart=restart))

    def parse(self, data, kinds):
        classification = self.run / 'classification.json'
        parsed = self.run / 'parsed.json'
        save_json(classification, kinds)
        prepare(argparse.Namespace(run=self.run, classification=classification))
        save_json(parsed, data)
        return argparse.Namespace(run=self.run, parsed=parsed)

    def test_full_entry_resumes_each_stage_and_retries_verified_commit(self):
        self.image(self.source / '票.png')
        args = argparse.Namespace(input=self.source, workspace_root=self.root, replace_full=False, restart=False)
        with patch('workspace.config_path', return_value=self.root / 'config.json'), \
                patch('workspace.ensure', return_value=Path(sys.executable)):
            first = start(args)
            self.assertEqual(first['stage'], 'classify')
            self.assertEqual(first['managed']['mode'], 'full')
            self.assertEqual([entry['path'] for entry in first['files']], ['票.png'])
            self.assertEqual(start(args), first)

            prepared = self.parse({'SRC-001': {'number': '00101', 'items': ['纸张'], 'amount': '20'}},
                                  {'SRC-001': {'kind': 'invoice'}})
            self.assertEqual(start(args), {**first, 'stage': 'parse'})

            with patch('workspace.publish_full', side_effect=OSError('injected publication failure')):
                with self.assertRaisesRegex(OSError, 'injected publication failure'):
                    commit_run(prepared)
            staged = self.run / 'staged'
            protected = (self.run / 'manifest.json', self.run / 'result.json', staged / WORKBOOK, staged / SNAPSHOT)
            before = {path: digest(path) for path in protected}
            self.assertFalse((self.output / WORKBOOK).exists())
            self.assertEqual(start(args), {**first, 'stage': 'commit'})
            args.restart = True
            with self.assertRaisesRegex(ValueError, '暂存结果已验证'):
                start(args)
            self.assertEqual({path: digest(path) for path in protected}, before)

        result = commit_run(prepared)
        self.assertEqual(digest(Path(result['workbook'])), before[staged / WORKBOOK])
        self.assertEqual(digest(Path(result['snapshot'])), before[staged / SNAPSHOT])
        self.assertFalse(self.run.exists())

    def test_full_resume_rejects_mismatched_manifest(self):
        self.image(self.source / '票.png')
        self.begin()
        path = self.run / 'manifest.json'
        saved = read_json(path)
        invalid = {
            'input': {**saved, 'input': str(self.incoming)},
            'output': {**saved, 'output': str(self.task / '其他结果')},
            'mode': {**saved, 'managed': {**saved['managed'], 'mode': 'incremental'}},
        }
        for field, manifest in invalid.items():
            save_json(path, manifest)
            for restart in (False, True):
                with self.subTest(field=field, restart=restart):
                    with self.assertRaisesRegex(ValueError, '本任务已有待完成的整理'):
                        self.begin(restart=restart)
                    self.assertEqual(read_json(path), manifest)

    def test_full_restart_rescans_unverified_classify_and_parse_stages(self):
        self.image(self.source / 'first.png')
        manifest = self.begin()
        copy_report = self.run / 'copy_failures.json'
        failures = [{'source': 'unreadable.png', 'reason': 'injected copy failure'}]
        save_json(copy_report, failures)

        for phase, name in (('classify', 'second.png'), ('parse', 'third.png')):
            with self.subTest(phase=phase):
                if phase == 'parse':
                    self.parse({}, {entry['id']: {'kind': 'screenshot'} for entry in manifest['files']})
                self.assertEqual(self.begin()['stage'], phase)
                self.image(self.source / name)
                rescanned = self.begin(restart=True)
                self.assertEqual(rescanned['stage'], 'classify')
                self.assertEqual({entry['path'] for entry in rescanned['files']},
                                 {entry['path'] for entry in manifest['files']} | {name})
                manifest = rescanned
                self.assertEqual(read_json(copy_report), failures)
                for file in ('classification.json', 'prepared.json', 'parsed.json'):
                    self.assertFalse((self.run / file).exists())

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
        snapshot = read_snapshot(self.output / SNAPSHOT)
        self.assertEqual(snapshot['workbook_sha256'], digest(master))
        self.assertEqual(len(snapshot['data']['files']), 4)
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

    def test_interrupted_publication_rolls_back_and_retries(self):
        from invoice import publish_directory

        self.image(self.source / '一张.png')
        self.begin()
        commit_run(self.parse({}, {'SRC-001': {'kind': 'unclassified'}}))
        master = self.output / WORKBOOK
        files = (master, self.output / SNAPSHOT, self.output / REVIEW / '发票审核.html')
        previous = {file: digest(file) for file in files}
        self.image(self.incoming / '另一张.png')
        identity = self.begin('incremental')['files'][0]['id']
        args = self.parse({identity: {'number': '0002', 'items': ['文具'], 'amount': 8}},
                          {identity: {'kind': 'invoice'}})

        def interrupted(source, destination):
            if source == self.run / 'staged':
                raise KeyboardInterrupt()
            publish_directory(source, destination)

        with patch('incremental.publish_directory', side_effect=interrupted):
            with self.assertRaises(KeyboardInterrupt):
                commit_run(args)
        self.assertTrue((self.incoming / '另一张.png').is_file())
        self.assertEqual({file: digest(file) for file in files}, previous)
        self.assertEqual(self.begin('incremental')['stage'], 'commit')
        result = commit_run(args)
        self.assertEqual(result['archived'], ['另一张.png'])
        self.assertEqual(digest(Path(result['backup'])), previous[master])
        self.assertEqual(digest(Path(result['snapshot_backup'])), previous[self.output / SNAPSHOT])
        self.assertEqual(len(Workbook(master.read_bytes()).sheets['invoice'].records), 1)

    def complete_with_invoice(self):
        self.image(self.source / '票.png')
        self.begin()
        return commit_run(self.parse({
            'SRC-001': {'number': '00101', 'items': ['纸张'], 'amount': '20'},
        }, {'SRC-001': {'kind': 'invoice'}}))

    def next_invoice(self, name='第二票.png'):
        self.image(self.incoming / name)
        file = next(entry for entry in self.begin('incremental')['files'] if entry['path'] == name)
        return self.parse({
            file['id']: {'number': '00101', 'items': ['纸张'], 'amount': '20'},
        }, {file['id']: {'kind': 'invoice'}})

    def formal_hashes(self):
        paths = (self.output / WORKBOOK, self.output / SNAPSHOT, self.output / REVIEW / '发票审核.html',
                 *sorted(path for path in (self.output / EVIDENCE).rglob('*') if path.is_file()))
        return {str(file.relative_to(self.output)): digest(file) for file in paths}

    def test_continuous_batches_keep_unique_keys_and_validate_only_new_rows(self):
        from incremental import BATCH_FOLDER, BATCH_WORKBOOK, merge_records

        self.complete_with_invoice()
        initial = read_snapshot(self.output / SNAPSHOT)
        expected_key = initial['data']['files'][0]['identities'][0]
        # The original directory remains present, but recognition depends only on the old snapshot.
        (self.source / '票.png').unlink()
        for count in (2, 3):
            with self.subTest(batch=count):
                args = self.next_invoice('票.png')  # Same relative name and bytes in every batch.

                def inspect_batch(*payload):
                    batch = Workbook((self.run / BATCH_FOLDER / BATCH_WORKBOOK).read_bytes())
                    sheet = batch.sheets['invoice']
                    self.assertEqual(list(sheet.records.values()), [f'INV-{count:03}'])
                    self.assertEqual(sheet.get(2, '发票号码'), '00101')
                    self.assertEqual(float(batch.sheets['summary'].rows[18]['R']), 20)
                    return merge_records(*payload)

                with patch('incremental.merge_records', side_effect=inspect_batch):
                    report = commit_run(args)
                self.assertEqual(report['duplicate_invoice_records'], count)
                snapshot = read_snapshot(self.output / SNAPSHOT)
                self.assertEqual(snapshot['data']['files'][0]['identities'][0], expected_key)
                keys = [entry['identities'][0][1] for entry in snapshot['data']['files']]
                self.assertEqual(len(set(keys)), count)
                self.assertEqual([entry['id'] for entry in snapshot['data']['files']],
                                 [f'SRC-{i:03}' for i in range(1, count + 1)])
                completed = Workbook((self.output / WORKBOOK).read_bytes())
                sheet = completed.sheets['invoice']
                self.assertEqual(len(sheet.records), count)
                self.assertEqual({sheet.get(index, '重复标识') for index in sheet.records}, {'重复组 DUP-001'})
                self.assertEqual({sheet.get(index, '人工审核情况') for index in sheet.records}, {'未审核'})
                page = read_preloaded(self.output / REVIEW / '发票审核.html')
                self.assertEqual([row['id'] for row in page['records']], list(sheet.records.values()))

    def test_missing_snapshot_is_recovered_without_reading_originals(self):
        self.complete_with_invoice()
        (self.output / SNAPSHOT).unlink()
        (self.source / '票.png').unlink()
        before = digest(self.output / WORKBOOK)
        args = self.next_invoice()
        self.assertEqual(self.begin('incremental')['stage'], 'parse')
        self.assertFalse((self.output / SNAPSHOT).exists())
        result = commit_run(args)
        migrated = read_snapshot(Path(result['snapshot_backup']))
        self.assertEqual(migrated['workbook_sha256'], before)
        self.assertTrue(migrated['data']['files'][0]['recovered_from_evidence'])
        self.assertEqual(migrated['data']['files'][0]['identities'][0][0], 'INV-001')
        self.assertEqual(read_snapshot(self.output / SNAPSHOT)['workbook_sha256'], digest(self.output / WORKBOOK))

    def test_missing_snapshot_with_unrecoverable_source_stops_before_scan(self):
        self.image(self.source / '票.png')
        (self.source / '未知格式.txt').write_text('opaque original', encoding='utf-8')
        manifest = self.begin()
        identity = next(entry['id'] for entry in manifest['files'] if entry['candidate'])
        commit_run(self.parse({
            identity: {'number': '00101', 'items': ['纸张'], 'amount': '20'},
        }, {identity: {'kind': 'invoice'}}))
        (self.output / SNAPSHOT).unlink()
        self.image(self.incoming / '新.png')
        old = digest(self.output / WORKBOOK)
        with patch('incremental.scan') as scan:
            with self.assertRaisesRegex(ValueError, '缺少可恢复的来源信息'):
                self.begin('incremental')
        scan.assert_not_called()
        self.assertFalse((self.output / SNAPSHOT).exists())
        self.assertEqual(digest(self.output / WORKBOOK), old)

    def test_incremental_stage_failures_leave_all_formal_files_unchanged(self):
        self.complete_with_invoice()
        args = self.next_invoice()
        previous = self.formal_hashes()
        batch = self.run / 'batch' / '本次补录.xlsx'
        from invoice import verify_workbook

        def reject_final(workbook, *params, **options):
            if isinstance(workbook, BytesIO):
                raise ValueError('injected final Excel verification')
            return verify_workbook(workbook, *params, **options)

        def mark_failed(result, _):
            result['files'][0]['copy_failed'] = True

        scenarios = (
            ('incremental.render_workbook', {'side_effect': OSError('injected stage workbook')}, False),
            ('incremental.verify_workbook', {'side_effect': ValueError('injected stage verification')}, True),
            ('incremental.merge_records', {'side_effect': ValueError('injected merge')}, True),
            ('incremental.verify_workbook', {'side_effect': reject_final}, True),
            ('incremental.archive', {'side_effect': mark_failed}, False),
            ('incremental.bundle_review_workbench', {'side_effect': OSError('injected HTML')}, True),
        )
        for target, options, retains_batch in scenarios:
            with self.subTest(target=target, options=list(options)):
                with patch(target, **options), patch('incremental.publish') as publish:
                    with self.assertRaisesRegex((OSError, ValueError), 'injected|证据复制失败'):
                        commit_run(args)
                    publish.assert_not_called()
                self.assertEqual(self.formal_hashes(), previous)
                self.assertTrue((self.incoming / '第二票.png').is_file())
                self.assertEqual(batch.is_file(), retains_batch)
        result = commit_run(args)
        self.assertEqual(result['archived'], ['第二票.png'])

    def test_independent_runs_and_recovery_after_directory_rename(self):
        self.complete_with_invoice()
        full = self.begin(replace=True)
        self.assertEqual(full['stage'], 'classify')
        args = self.next_invoice()
        self.assertEqual(args.run.name, INCREMENTAL_RUN)
        self.assertTrue((self.task / RUN / 'manifest.json').is_file())

        with patch('incremental.publish', side_effect=KeyboardInterrupt):
            with self.assertRaises(KeyboardInterrupt):
                commit_run(args)
        rollback = self.run / 'previous'
        # Match the on-disk state left by a hard stop between the two renames.
        self.output.rename(rollback)
        self.assertFalse(self.output.exists())
        self.assertTrue((rollback / WORKBOOK).is_file())
        self.assertTrue((rollback / SNAPSHOT).is_file())
        self.assertTrue((rollback / REVIEW / '发票审核.html').is_file())
        self.assertEqual(self.begin('incremental')['stage'], 'commit')
        result = commit_run(args)
        self.assertTrue(Path(result['workbook']).is_file())
        self.assertEqual(self.begin(), full)

    def test_unchanged_failed_inputs_are_not_recognized_in_later_batches(self):
        self.complete_with_invoice()
        failed = self.incoming / '待人工.png'
        self.image(failed)
        identity = self.begin('incremental')['files'][0]['id']
        commit_run(self.parse({}, {identity: {'kind': 'screenshot'}}))
        self.assertTrue(failed.is_file())
        with self.assertRaisesRegex(ValueError, '没有待处理文件'):
            self.begin('incremental')
        Image.new('RGB', (32, 32), color='white').save(failed)
        manifest = self.begin('incremental')
        self.assertEqual([(entry['path'], entry['id']) for entry in manifest['files']], [('待人工.png', 'SRC-003')])

    def test_single_screenshot_adds_every_order_even_with_missing_amount(self):
        self.complete_with_invoice()
        self.image(self.incoming / '订单.png')
        identity = self.begin('incremental')['files'][0]['id']
        result = commit_run(self.parse({identity: {'platform': '淘宝', 'orders': [
            {'amount': '15.50', 'boundary': '1-10'},
            {'amount': None, 'boundary': '11-20', 'reason': '金额无法识别'},
        ]}}, {identity: {'kind': 'screenshot'}}))
        self.assertEqual(result['source_count'], 1)
        self.assertEqual(result['screenshot_rows'], 2)
        sheet = Workbook((self.output / WORKBOOK).read_bytes()).sheets['screenshot']
        self.assertEqual(list(sheet.records.values()), ['IMG-002-01', 'IMG-002-02'])
        self.assertEqual(float(sheet.get(2, '实际支付金额')), 15.50)
        self.assertIsNone(sheet.get(3, '实际支付金额'))
        self.assertEqual(sheet.get(3, '金额识别状态'), '待人工核实')
        self.assertEqual(sheet.evidence(2), sheet.evidence(3))
        self.assertTrue((self.output / sheet.evidence(3)).is_file())

    def test_managed_full_runs_without_the_incremental_module(self):
        with patch.dict(sys.modules, {'incremental': None}):
            result = self.complete_with_invoice()
        self.assertEqual(read_snapshot(Path(result['snapshot']))['workbook_sha256'], digest(Path(result['workbook'])))

    def test_inherits_notes_review_and_checkbox_after_rows_are_sorted(self):
        from invoice import sheet_notes, sheet_relationships
        from workbook import INCLUDE, VML_EXCEL, checkbox_value_column

        self.image(self.source / '截图.png')
        self.begin()
        commit_run(self.parse({'SRC-001': {'platform': '淘宝', 'orders': [
            {'amount': '19.50', 'merchant': '原店铺', 'boundary': '1-10'},
            {'amount': None, 'reason': '原金额备注', 'boundary': '11-20'},
        ]}}, {'SRC-001': {'kind': 'screenshot'}}))
        master = self.output / WORKBOOK
        old = Workbook(master.read_bytes())
        sheet = old.sheets['screenshot']
        for field, value in {'店铺名称': '人工修改', '商品名称': '笔记本', '业务类型': '商品采购',
                             '替票状态': '无需替票', '备注': '用户备注', '人工审核情况': '修改后确认'}.items():
            cell_value(sheet.cells[sheet.columns[field] + '2'], value, 'inlineStr')
        cell_value(sheet.cells[sheet.columns[checkbox_value_column(INCLUDE)] + '2'], '0', 'b')
        cell_value(sheet.cells[sheet.columns['人工审核情况'] + '3'], '核对完成（存在无法确定项）', 'inlineStr')

        comments = old.package.xml(sheet.related('comments'))
        amount_note = next(item for item in comments.iter(MAIN_NS + 'comment')
                           if item.get('ref') == sheet.columns['实际支付金额'] + '3')
        amount_note.find('.//' + MAIN_NS + 't').text = '用户自定义 Notes'
        comments.find('.//' + MAIN_NS + 'author').text = '审阅员'
        first, second = [row for row in sheet.grid if row.get('r') in ('2', '3')]
        hidden = {sheet.columns[checkbox_value_column(INCLUDE)]}
        first_cells, second_cells = ([node for node in row if node.get('r').rstrip('0123456789') not in hidden]
                                     for row in (first, second))
        for cells, other, other_index in ((first_cells, second, '3'), (second_cells, first, '2')):
            for node in cells:
                node.set('r', node.get('r').rstrip('0123456789') + other_index)
                other.append(node)
        for note in comments.iter(MAIN_NS + 'comment'):
            address = note.get('ref')
            number = '3' if address.endswith('2') else '2'
            note.set('ref', address.rstrip('0123456789') + number)
        vml = old.package.xml(sheet.related('vmlDrawing', 'legacyDrawing'))
        for node in vml.iter(VML_EXCEL + 'ClientData'):
            if node.get('ObjectType') == 'Checkbox':
                anchor = node.find(VML_EXCEL + 'Anchor')
                values = list(map(int, anchor.text.split(',')))
                delta = 1 if values[2] == 1 else -1
                values[2] += delta
                values[6] += delta
                anchor.text = ', '.join(map(str, values))
        master.write_bytes(old.package.write())
        commit_run(self.next_invoice())
        rebuilt = Workbook(master.read_bytes()).sheets['screenshot']
        rows = {identifier: index for index, identifier in rebuilt.records.items()}
        first = rows['IMG-001-01']
        second = rows['IMG-001-02']
        self.assertEqual(rebuilt.get(first, '店铺名称'), '人工修改')
        self.assertEqual(rebuilt.get(first, '商品名称'), '笔记本')
        self.assertEqual(rebuilt.get(first, '业务类型'), '商品采购')
        self.assertEqual(rebuilt.get(first, '替票状态'), '无需替票')
        self.assertEqual(rebuilt.get(first, '备注'), '用户备注')
        self.assertEqual(rebuilt.get(first, '人工审核情况'), '修改后确认')
        self.assertEqual(rebuilt.get(first, checkbox_value_column(INCLUDE)), '0')
        self.assertEqual(rebuilt.get(second, '人工审核情况'), '核对完成（存在无法确定项）')
        self.assertIsNone(rebuilt.get(second, '实际支付金额'))
        with ZipFile(master) as archive:
            notes = sheet_notes(archive, rebuilt.part, sheet_relationships(archive, rebuilt.part), with_authors=True)
        self.assertEqual(notes[rebuilt.columns['实际支付金额'] + str(second)],
                         {'text': '用户自定义 Notes', 'author': '审阅员'})
        page = read_preloaded(self.output / REVIEW / '发票审核.html')
        page_rows = {row['id']: row for row in page['records']}
        self.assertIn('paid', page_rows['IMG-001-02']['unknown'])
