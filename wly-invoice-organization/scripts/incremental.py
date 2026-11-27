"""Verify new records, merge structured data, and publish a complete replacement."""

from collections import defaultdict
from copy import deepcopy
from datetime import datetime
from hashlib import sha256
from io import BytesIO
from pathlib import Path, PurePosixPath
import os
import shutil
from uuid import uuid4

from history import load_history
from invoice import (
    PARSE_KINDS, PRELOADED_PAGE, archive, bundle_review_workbench, digest, duplicate_groups, input_file,
    parse_batch, previous_workbook_edits, publish_directory, read_json, report, safe_evidence, save_json, scan,
    verify_groups, verify_sources, verify_workbook,
)
from invoice_data import SNAPSHOT, read_snapshot, write_snapshot
from record_duplicates import assign_records, previous_batch
from review_workbench import read_preloaded
from workbook import RECORD_LAYOUT, canonical_data, render_workbook
from workbook_history import preserve_cell_styles
from workspace import (
    EVIDENCE, EVIDENCE_KINDS, LAYOUTS, PROCESSED, REVIEW, VERSIONS, WORKBOOK,
    add_files, directory, main_hash, verify_page,
)


BATCH_WORKBOOK = '本次补录.xlsx'
BATCH_FOLDER = 'batch'
SEALED_FILE = 'publication.json'
PREVIOUS_OUTPUT = 'previous'
FORMAL_FILES = (WORKBOOK, SNAPSHOT, f'{REVIEW}/{PRELOADED_PAGE}')


def snapshot_hash(output):
    path = output / SNAPSHOT
    return digest(safe_evidence(output, SNAPSHOT)) if path.exists() or path.is_symlink() else None


def review_hash(output):
    page = output / REVIEW / PRELOADED_PAGE
    return digest(safe_evidence(output, page.relative_to(output))) if page.exists() or page.is_symlink() else None


def full_input_for(output):
    return output.parent / next(name for name, result in LAYOUTS.items() if result == output.name)


def check_previous(output, manifest):
    managed = manifest['managed']
    if (main_hash(output), snapshot_hash(output), review_hash(output)) != (
            managed['previous'], managed['previous_snapshot'], managed['previous_review']):
        raise ValueError('完成表、历史快照或审核页在补录期间已修改，请基于当前版本重新开始')


def unarchived_sources(source, files):
    """Recognize inputs retained after the associated record has already been published."""
    signatures = defaultdict(set)
    for entry in files:
        if batch := entry.get('incremental_batch'):
            archived = source / PROCESSED / batch / entry['path']
            if not archived.is_file():
                signatures[entry['path']].add(entry.get('original_sha256'))
    return signatures


def begin(args, output):
    run = args.run
    manifest_path = run / 'manifest.json'
    if manifest_path.is_file():
        manifest = read_json(manifest_path)
        if (Path(manifest['input']), Path(manifest['output'])) != (args.input.resolve(), output):
            raise ValueError('暂存补录的输入或输出路径与本次任务不符')
        if not getattr(args, 'restart', False):
            phase = ('commit' if (run / SEALED_FILE).is_file() else
                     'parse' if (run / 'prepared.json').is_file() else 'classify')
            return {**manifest, 'stage': phase}
        if (run / PREVIOUS_OUTPUT).exists() or ((run / SEALED_FILE).is_file() and not (run / 'staged').exists()):
            raise ValueError('本次补录已进入发布过程，请重试提交以确认正式结果')
        shutil.rmtree(directory(run))

    previous = main_hash(output)
    if previous is None:
        raise ValueError(f'缺少主工作簿：{output / WORKBOOK}')
    prior_snapshot = snapshot_hash(output)
    prior_review = review_hash(output)
    _, history = load_history(output / WORKBOOK, output, full_input_for(output), EVIDENCE, EVIDENCE_KINDS)
    directory(args.input / PROCESSED, required=False)
    next_source = max((int(entry['id'][4:]) for entry in history['files']), default=0) + 1
    next_nonstandard = max((int(identifier[4:]) for entry in history['files'] if entry.get('kind') == 'nonstandard'
                            for identifier, _ in entry['identities']), default=0) + 1
    managed = {'mode': 'incremental', 'output': str(output), 'previous': previous,
               'previous_snapshot': prior_snapshot, 'previous_review': prior_review, 'next_source': next_source,
               'next_nonstandard': next_nonstandard, 'processed': PROCESSED, 'previous_batch': previous_batch(history),
               'batch': datetime.now().strftime('%Y%m%d-%H%M%S') + '-' + uuid4().hex[:8]}
    run.mkdir(exist_ok=True)
    pending = unarchived_sources(args.input, history['files'])
    manifest = scan(args, managed=managed,
                    exclude=lambda entry: bool(entry.get('original_sha256'))
                    and entry['original_sha256'] in pending.get(entry['path'], ()))
    for entry in manifest['files']:
        if failure := entry.get('integrity_issue') or (entry.get('issue') if 'ext' not in entry else None):
            manifest_path.unlink()
            raise ValueError(f"{entry['path']}：{failure}")
    check_previous(output, manifest)
    if not manifest['files']:
        manifest_path.unlink()
        run.rmdir()
        return {**manifest, 'stage': 'no_pending_files', 'status': 'no_pending_files', 'source_count': 0}
    return {**manifest, 'stage': 'classify', 'history_migration': prior_snapshot is None}


def fresh_folder(folder):
    if folder.exists():
        shutil.rmtree(directory(folder))
    directory(folder, required=False).mkdir()
    return folder


def prepare_batch(args, manifest):
    batch = fresh_folder(args.run / BATCH_FOLDER)
    result = read_json(args.run / 'prepared.json')
    parse_batch(args, result, manifest['managed']['next_nonstandard'])
    result.update(evidence_dir=EVIDENCE, evidence_kinds=EVIDENCE_KINDS, layout_version=RECORD_LAYOUT)
    verify_sources(manifest, result)
    for entry in result['files']:
        entry['incremental_batch'] = manifest['managed']['batch']
    archive(result, batch)

    # The batch workbook has its own evidence root, totals and duplicate groups.
    batch_result = deepcopy(result)
    batch_result['groups'] = duplicate_groups(batch_result['files'])
    assign_records(batch_result, history={'files': [], 'last_batch': manifest['managed'].get('previous_batch', 1)})
    save_json(batch / '本次补录数据.json', batch_result)
    failed = [f"{entry['path']} ({'；'.join(entry['issues'])})"
              for entry in result['files'] if entry.get('copy_failed')]
    if failed:
        raise ValueError(f'补录证据复制失败，正式结果保持原样：{", ".join(failed)}')
    path = batch / BATCH_WORKBOOK
    path.write_bytes(render_workbook(canonical_data(batch_result), batch))
    verify_groups(batch_result)
    verify_workbook(path, batch, batch_result, check_values=True)
    return result, batch


def merge_records(history, fresh):
    combined = {**fresh, 'input': history['input'], 'files': [*history['files'], *fresh['files']]}
    combined['groups'] = duplicate_groups(combined['files'], previous_groups=history['groups'])
    assign_records(combined, history=history)
    verify_groups(combined)
    return combined


def stage_output(args, manifest, output):
    check_previous(output, manifest)
    managed = manifest['managed']
    original, history = load_history(output / WORKBOOK, output, full_input_for(output), EVIDENCE, EVIDENCE_KINDS)
    before = fresh_folder(args.run / 'before')
    shutil.copy2(output / WORKBOOK, before / WORKBOOK)
    if main_hash(before) != managed['previous']:
        raise ValueError('主工作簿备份与补录开始时的版本不符')
    if managed['previous_snapshot'] is not None:
        shutil.copy2(output / SNAPSHOT, before / SNAPSHOT)
        if snapshot_hash(before) != managed['previous_snapshot']:
            raise ValueError('结构化快照备份与补录开始时的版本不符')
    fresh, batch = prepare_batch(args, manifest)
    previous_workbook_edits(before / WORKBOOK, history['files'], strict=True)
    if not (before / SNAPSHOT).exists():
        write_snapshot(before, history, managed['previous'])
    combined = merge_records(history, fresh)

    staging = args.run / 'staged'
    if staging.exists():
        shutil.rmtree(directory(staging))
    directory(staging, required=False)
    excluded = {WORKBOOK, SNAPSHOT, REVIEW}  # All three get generated for the same new version.
    shutil.copytree(output, staging, symlinks=True,
                    ignore=lambda folder, _: excluded if Path(folder) == output else ())
    backup = staging / VERSIONS / f"{managed['batch']}_补录前"
    directory(backup.parent, required=False).mkdir(exist_ok=True)
    shutil.copytree(before, backup)
    add_files(batch / EVIDENCE, staging)

    combined.update(workbook_name=WORKBOOK, review_directory=REVIEW, phase='final')
    canonical = canonical_data(combined)
    workbook = preserve_cell_styles(original, render_workbook(canonical, staging))
    verify_workbook(BytesIO(workbook), staging, combined, check_values=True)
    (staging / WORKBOOK).write_bytes(workbook)
    write_snapshot(staging, combined, sha256(workbook).hexdigest())
    previous = read_preloaded(output / REVIEW / PRELOADED_PAGE)
    previous.setdefault('previousDatasets', []).insert(0, managed['previous'])
    bundle_review_workbench(staging, canonical, workbook, directory=REVIEW, workbook_name=WORKBOOK,
                            previous=previous, evidence_root=output)
    verify_page(staging, workbook, combined, canonical=canonical)

    ids = {entry['id'] for entry in fresh['files']}
    batch_report = {**combined, 'input': fresh['input'],
                    'files': [entry for entry in combined['files'] if entry['id'] in ids]}
    backup_path = backup.relative_to(staging)
    expected_paths = (*FORMAL_FILES, backup_path / WORKBOOK, backup_path / SNAPSHOT)
    seal = {'hashes': {str(name).replace(chr(92), '/'): digest(safe_evidence(staging, name))
                       for name in expected_paths},
            'report': batch_report, 'backup': backup_path.as_posix()}
    verify_sources(manifest, batch_report)
    check_previous(output, manifest)
    save_json(args.run / SEALED_FILE, seal)
    return seal


def verify_sealed(folder, seal):
    if any(digest(safe_evidence(folder, path)) != expected for path, expected in seal['hashes'].items()):
        raise ValueError('待发布的完成表、快照或审核页面已变更')
    snapshot = read_snapshot(folder / SNAPSHOT)
    if snapshot['workbook_sha256'] != seal['hashes'][WORKBOOK]:
        raise ValueError('待发布结构化快照与完成表版本不一致')
    page = read_preloaded(folder / REVIEW / PRELOADED_PAGE)
    for source in page['sources'].values():
        for relative in source.get('pages', ()):
            safe_evidence(folder, relative)
    # Verify recorded evidence content again when resuming a sealed publication.
    for entry in snapshot['data']['files']:
        if relative := entry.get('evidence'):
            path = safe_evidence(folder, relative)
            if digest(path) != entry['original_sha256']:
                raise ValueError(f'待发布证据内容已变更：{relative}')


def publish(run, output, manifest, seal):
    staged = directory(run / 'staged', required=False)
    previous = directory(run / PREVIOUS_OUTPUT, required=False)
    if not staged.exists():
        # A retry after installation may still need to archive the incoming files.
        verify_sealed(output, seal)
        return

    try:
        if not previous.exists():
            verify_sealed(staged, seal)
            check_previous(output, manifest)
            publish_directory(directory(output), previous)
        check_previous(previous, manifest)
        verify_sealed(staged, seal)
        if output.exists() or output.is_symlink():
            raise ValueError('准备发布期间任务结果目录已经出现，请检查是否有其他写入')
        publish_directory(staged, output)
    except BaseException:
        if previous.exists() and not output.exists() and not output.is_symlink():
            publish_directory(previous, output)
        raise


def archive_processed(source, result):
    folder = directory(source / PROCESSED, required=False)
    batch = result['managed']['batch']
    moved, failed = [], []
    for entry in result['files']:
        if entry.get('kind') not in PARSE_KINDS or entry.get('parse_failed') or not entry.get('evidence'):
            continue
        relative = PurePosixPath(entry['path'])
        original = source / relative
        archived = folder / batch / relative
        try:
            if not archived.exists():
                original = input_file(source, entry)
                if digest(original) != entry['original_sha256']:
                    raise ValueError('原件内容已修改')
                directory(archived.parent, required=False).mkdir(parents=True, exist_ok=True)
                if os.name == 'nt':
                    original.rename(archived)
                else:
                    os.link(original, archived)
            if digest(safe_evidence(source, archived.relative_to(source))) != entry['original_sha256']:
                raise ValueError('已处理目录包含不同内容的文件')
            if original.exists():
                if not original.samefile(archived) or digest(input_file(source, entry)) != entry['original_sha256']:
                    raise ValueError('原件已被替换，已保留现有原件')
                original.unlink()
            moved.append(relative.as_posix())
        except (OSError, ValueError) as error:
            failed.append({'source': relative.as_posix(), 'reason': str(error)})
    return moved, failed


def commit(args, manifest, output):
    run = args.run
    sealed = run / SEALED_FILE
    seal = read_json(sealed) if sealed.is_file() else stage_output(args, manifest, output)
    result = seal['report']
    if (run / 'staged').exists():
        verify_sources(manifest, result)
    publish(run, output, manifest, seal)
    moved, failed = archive_processed(Path(manifest['input']), result)
    backup = output / seal['backup']
    response = {**report(result), 'backup': str(backup / WORKBOOK), 'snapshot_backup': str(backup / SNAPSHOT),
                'snapshot': str(output / SNAPSHOT), 'archived': moved, 'archive_failures': failed}
    try:
        shutil.rmtree(directory(run))
    except OSError as error:
        response['cleanup_warning'] = str(error)
    return response
