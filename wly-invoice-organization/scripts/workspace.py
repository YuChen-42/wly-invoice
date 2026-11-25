"""Resolve the fixed workspace layout and start a managed processing run."""

import argparse
from datetime import datetime
from hashlib import sha256
from io import BytesIO
import json
import os
from pathlib import Path, PurePosixPath
import shutil
import subprocess
import sys
from uuid import uuid4

from environment import ensure, exclusive
from initialization import initialize
from invoice import (
    PARSE_KINDS, PRELOADED_PAGE, archive, bundle_review_workbench, digest,
    duplicate_groups, input_file, is_redirect, parse_batch, publish_directory,
    read_json, report, safe_evidence, save_json, scan, verify_groups, verify_sources,
    verify_workbook,
)


FULL = '原始材料'
INCREMENTAL = '增量补录'
OUTPUT = '整理结果'
LAYOUTS = {FULL: OUTPUT, 'B': 'B_整理结果'}
WORKBOOK = '完成表.xlsx'
EVIDENCE = '证据文件'
EVIDENCE_KINDS = {'screenshot': '截图', 'invoice': '发票', 'unclassified': '待分类', 'nonstandard': '截图'}
REVIEW = '审核页面'
VERSIONS = '版本备份'
PROCESSED = '已处理'
RUN = '.发票运行'
SKILL = Path(__file__).resolve().parents[1]


def config_path():
    if os.name == 'nt':
        base = Path(os.environ.get('APPDATA') or Path.home() / 'AppData' / 'Roaming')
    else:
        base = Path(os.environ.get('XDG_CONFIG_HOME') or Path.home() / '.config')
    return base / 'InvoiceOrganizer' / 'config.json'


def overlaps(a, b):
    return a.is_relative_to(b) or b.is_relative_to(a)


def directory(path, *, required=True):
    if (required or path.exists() or path.is_symlink()) and (
            not path.is_dir() or is_redirect(path) or path.resolve() != path.absolute()):
        raise ValueError(f'要求使用普通目录，且路径不能经过链接：{path}')
    return path


def workspace_for(root, source):
    task = source.parent
    inputs = LAYOUTS.keys() | {INCREMENTAL}
    if task.parent == root and source.name in inputs:
        full = source.name
        incremental = full == INCREMENTAL
        if incremental:
            candidates = [name for name in LAYOUTS if (task / name).is_dir()]
            if len(candidates) != 1:
                raise ValueError('无法确定增量补录对应的任务布局，请检查原始材料和结果目录')
            full = candidates[0]
        directory(task / full)
        directory(task / INCREMENTAL)
        output = directory(task / LAYOUTS[full], required=not (task / RUN / 'previous').is_dir())
        return ('incremental' if incremental else 'full'), output
    reserved = source.name.casefold() in {name.casefold() for name in inputs}
    siblings = inputs | set(LAYOUTS.values())
    paired = any(name != source.name and (task / name).is_dir() for name in siblings)
    if overlaps(root, source) or (reserved and paired):
        raise ValueError(f'输入目录层级不符合工作区约定，请使用普通外部目录或 {root}/任务/{FULL}、{INCREMENTAL}')
    return 'initialize', None


def start(args):
    source = directory(args.input.absolute())
    settings = config_path()
    if not settings.exists() and args.workspace_root is None:
        return {'status': 'requires_workspace_root', 'config': str(settings)}
    settings.parent.mkdir(parents=True, exist_ok=True)
    with exclusive(settings.with_suffix('.lock')):
        configured = read_json(settings)['workspace_root'] if settings.exists() else None
        if settings.exists() and (not isinstance(configured, str) or not Path(configured).is_absolute()):
            raise ValueError(f'全局根目录配置无效：{settings}')
        root = Path(configured).resolve() if configured is not None else args.workspace_root.resolve()
        if args.workspace_root is not None and args.workspace_root.resolve() != root:
            raise ValueError(f'指定的全局根目录与已保存的配置不一致：{root}')
        if overlaps(root, SKILL) or overlaps(source, SKILL):
            raise ValueError('工作区与输入必须位于 Skill 安装目录之外')
        mode, output = workspace_for(root, source)
        root.mkdir(parents=True, exist_ok=True)
        python = ensure(root)
        if configured is None:
            save_json(settings, {'workspace_root': str(root)})
        failures = []
        if mode == 'initialize':
            task, failures = initialize(root, source, FULL, INCREMENTAL, OUTPUT)
            source = task / FULL
            output = task / OUTPUT
            mode = 'full'
        run = directory(source.parent / RUN, required=False)
        command = [str(python), '-B', str(SKILL / 'scripts' / 'invoice.py'), 'begin',
                   str(source), '--run', str(run), '--mode', mode, '--workspace-root', str(root)]
        if args.replace_full:
            command.append('--replace-full')
        if args.restart:
            command.append('--restart')
        result = subprocess.run(command, capture_output=True, text=True, encoding='utf-8')
        if result.returncode:
            if run.is_dir() and not any(run.iterdir()):
                run.rmdir()
            details = json.dumps(failures, ensure_ascii=False) if failures else ''
            raise ValueError(' '.join(filter(None, (result.stderr.strip(), details))))
        if failures:
            save_json(run / 'copy_failures.json', failures)
        return {**json.loads(result.stdout), 'python': str(python), 'run': str(run), 'output': str(output),
                'copy_failures': failures or (read_json(run / 'copy_failures.json')
                                                if (run / 'copy_failures.json').is_file() else [])}


def main_hash(output):
    path = output / WORKBOOK
    if path.exists() or path.is_symlink():
        return digest(safe_evidence(output, WORKBOOK))
    return None


def empty_output(output):
    allowed = {VERSIONS, REVIEW, EVIDENCE}
    for path in output.iterdir():
        if path.name not in allowed or not path.is_dir() or is_redirect(path):
            return False
        children = tuple(path.iterdir())
        if path.name == EVIDENCE:
            if any(child.name not in EVIDENCE_KINDS.values() or not child.is_dir()
                   or is_redirect(child) or any(child.iterdir()) for child in children):
                return False
        elif children:
            return False
    return True


def begin_run(args):
    from incremental import Workbook

    source, root = args.input.resolve(), args.workspace_root.resolve()
    mode, output = workspace_for(root, source)
    if args.mode != mode or args.run != source.parent / RUN:
        raise ValueError('输入、运行目录与全局工作区的固定层级不符')
    with exclusive(root / '.venv' / '.invoice-organizer.lock'):
        manifest = args.run / 'manifest.json'
        if manifest.is_file():
            saved = read_json(manifest)
            if saved['input'] != str(source) or saved['managed']['mode'] != mode or Path(saved['output']) != output:
                raise ValueError(f'本任务已有待完成的整理：{saved["input"]}')
            phase = ('commit' if (args.run / 'result.json').is_file() else
                     'parse' if (args.run / 'prepared.json').is_file() else 'classify')
            if not getattr(args, 'restart', False):
                return {**saved, 'stage': phase}
            if phase == 'commit':
                raise ValueError('本次暂存结果已验证，请重试提交以保护待发布的版本')
            copy_report = args.run / 'copy_failures.json'
            failures = read_json(copy_report) if copy_report.is_file() else None
            shutil.rmtree(directory(args.run))
            if failures:
                args.run.mkdir()
                save_json(copy_report, failures)
        old = main_hash(output)
        if args.mode == 'full':
            if old and not args.replace_full:
                raise ValueError('完成表.xlsx 已存在。请先明确是否重做完整整理，确认后使用 --replace-full 备份旧成果')
            if old is None and not empty_output(output):
                raise ValueError('结果目录包含已有内容，但缺少完成表.xlsx。请先检查这些文件')
            next_source = next_nonstandard = 1
        else:
            if old is None:
                raise ValueError(f'缺少主工作簿：{output / WORKBOOK}')
            book = Workbook((output / WORKBOOK).read_bytes())
            book.canonical((output,))
            book.file_history()
            next_source, next_nonstandard = book.next_ids()
            directory(source / PROCESSED, required=False)
        managed = {'mode': args.mode, 'output': str(output), 'previous': old,
                   'next_source': next_source, 'next_nonstandard': next_nonstandard,
                   'processed': PROCESSED,
                   'batch': datetime.now().strftime('%Y%m%d-%H%M%S') + '-' + uuid4().hex[:8]}
        args.run.mkdir(exist_ok=True)
        result = scan(args, managed=managed)
        if not result['files']:
            manifest.unlink()
            raise ValueError(f'没有待处理文件：{source}')
        return {**result, 'stage': 'classify'}


def upload_file(source, destination, *, overwrite=True):
    """Publish a verified copy atomically, retaining the staged file for recovery."""
    temporary = destination.with_name(f'.{destination.name}.{uuid4().hex}.tmp')
    try:
        with source.open('rb') as original, temporary.open('xb') as copied:
            shutil.copyfileobj(original, copied)
            copied.flush()
            os.fsync(copied.fileno())
        if overwrite:
            temporary.replace(destination)
        elif os.name == 'nt':
            temporary.rename(destination)
        else:
            os.link(temporary, destination)
    finally:
        temporary.unlink(missing_ok=True)


def add_files(folder, output):
    if not folder.is_dir():
        return
    directory(output / folder.name, required=False).mkdir(exist_ok=True)
    for source in sorted(folder.rglob('*')):
        relative = source.relative_to(folder.parent)
        destination = output / relative
        if source.is_dir():
            directory(destination, required=False).mkdir(exist_ok=True)
        elif destination.exists() or destination.is_symlink():
            if digest(source) != digest(safe_evidence(output, relative)):
                raise ValueError(f'已有证据或预览文件与提交内容冲突：{relative}')
        else:
            upload_file(source, destination, overwrite=False)


def verify_page(staging, workbook, result):
    from base64 import b64decode
    from review_workbench import read_preloaded

    page = staging / REVIEW / PRELOADED_PAGE
    payload = read_preloaded(page)
    if (payload.get('datasetId') != sha256(workbook).hexdigest() or payload.get('workbookName') != WORKBOOK
            or len({record['key'] for record in payload.get('records', ())}) != len(payload.get('records', ()))):
        raise ValueError('审核页面与完成表数据不一致')
    expected = {entry['id'] for entry in result['files'] if entry.get('kind') in PARSE_KINDS}
    if not expected <= payload['sources'].keys():
        raise ValueError('审核页面缺少新增来源')
    slot = '<script id="preloaded-xlsx" type="application/octet-stream">'
    with page.open(encoding='utf-8') as stream:
        for line in stream:
            if slot in line and b64decode(line.split(slot, 1)[1].split('</script>', 1)[0], validate=True) == workbook:
                return
    raise ValueError('审核页面内嵌工作簿与完成表不符')


def render_run(args, result, staging, output):
    from incremental import append_workbook
    from review_workbench import read_preloaded
    from workbook import BUSINESS_REVIEW_LAYOUT, canonical_data, render_workbook

    managed = result['managed']
    parse_batch(args, result, managed['next_nonstandard'])
    result.update(workbook_name=WORKBOOK, evidence_dir=EVIDENCE, evidence_kinds=EVIDENCE_KINDS,
                  review_directory=REVIEW, layout_version=BUSINESS_REVIEW_LAYOUT, phase='final')
    manifest = read_json(args.run / 'manifest.json')
    verify_sources(manifest, result)
    archive(result, staging)
    previous = None
    incremental = managed['mode'] == 'incremental'
    if incremental:
        old = (output / WORKBOOK).read_bytes()
        if sha256(old).hexdigest() != managed['previous']:
            raise ValueError('主工作簿在识别期间已修改。请选择最新文件重新开始补录')
        workbook, canonical = append_workbook(old, staging, output, result)
        previous = read_preloaded(output / REVIEW / PRELOADED_PAGE)
        previous.setdefault('previousDatasets', []).insert(0, managed['previous'])
    else:
        result['groups'] = duplicate_groups(result['files'])
        canonical = canonical_data(result)
        workbook = render_workbook(canonical, staging)
        verify_groups(result)
        verify_workbook(BytesIO(workbook), staging, result)
        if managed['previous']:
            versions = directory(output / VERSIONS, required=False)
            if versions.exists():
                shutil.copytree(versions, staging / VERSIONS, symlinks=True)
            directory(staging / VERSIONS, required=False).mkdir(exist_ok=True)
            backup = staging / VERSIONS / (managed['batch'] + '_完整整理前')
            shutil.copytree(output, backup, symlinks=True,
                            ignore=lambda folder, _: [VERSIONS] if Path(folder) == output else [])
            if digest(backup / WORKBOOK) != managed['previous']:
                raise ValueError('完整整理备份与当前完成表不一致')
            result['backup'] = str(output / backup.relative_to(staging))
        else:
            (staging / VERSIONS).mkdir()
    (staging / WORKBOOK).write_bytes(workbook)
    bundle_review_workbench(staging, canonical, workbook, directory=REVIEW, workbook_name=WORKBOOK,
                            previous=previous, evidence_root=output if incremental else None)
    verify_page(staging, workbook, result)
    verify_sources(manifest, result)
    result['committed_hash'] = sha256(workbook).hexdigest()
    save_json(args.run / 'result.json', result)


def publish_full(run, staging, output, result):
    previous = run / 'previous'
    if not staging.exists():
        if main_hash(output) != result['committed_hash']:
            raise ValueError('无法验证已发布的完整整理结果')
        return
    if not previous.exists():
        if main_hash(output) != result['managed']['previous']:
            raise ValueError('现有完成表在整理期间已修改')
        publish_directory(output, previous)
    try:
        publish_directory(staging, output)
    except OSError:
        if not output.exists():
            publish_directory(previous, output)
        raise


def backup_incremental(output, managed):
    versions = directory(output / VERSIONS, required=False)
    versions.mkdir(exist_ok=True)
    backup = versions / (managed['batch'] + '_完成表.xlsx')
    original = managed['previous']
    if not backup.exists():
        if main_hash(output) != original:
            raise ValueError('主工作簿在识别期间已修改，请重新开始补录')
        upload_file(output / WORKBOOK, backup, overwrite=False)
    if digest(safe_evidence(output, backup.relative_to(output))) != original:
        raise ValueError('版本备份与补录前的完成表不一致')
    return backup


def publish_incremental(staging, output, result):
    original = result['managed']['previous']
    current = main_hash(output)
    if current not in (original, result['committed_hash']):
        raise ValueError('主工作簿在识别期间已修改，请重新开始补录')
    review = directory(output / REVIEW, required=False)
    if current == original and current != result['committed_hash']:
        add_files(staging / EVIDENCE, output)
        current_review = review / PRELOADED_PAGE
        if not review.exists():
            shutil.copytree(staging / REVIEW, review, ignore=shutil.ignore_patterns(PRELOADED_PAGE))
        else:
            if current_review.is_symlink():
                raise ValueError('审核页面不能是符号链接')
            add_files(staging / REVIEW / 'preview', review)
        if main_hash(output) != original:
            raise ValueError('主工作簿在发布期间已修改')
        upload_file(staging / WORKBOOK, output / WORKBOOK)
    # The staged page remains available if publication was interrupted after the workbook change.
    upload_file(staging / REVIEW / PRELOADED_PAGE, review / PRELOADED_PAGE)
    verify_page(output, (output / WORKBOOK).read_bytes(), result)


def move_processed(source, result):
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
                    # POSIX rename can replace a file. Linking keeps both names on interruption.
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


def commit_run(args):
    run = args.run
    manifest = read_json(run / 'manifest.json')
    source = Path(manifest['input'])
    output = Path(manifest['output'])
    root = source.parent.parent
    mode, expected_output = workspace_for(root, source)
    if source.parent / RUN != run or expected_output != output or manifest['managed']['mode'] != mode:
        raise ValueError('本次运行目录与任务路径不符')
    with exclusive(root / '.venv' / '.invoice-organizer.lock'):
        staging = run / 'staged'
        frozen = run / 'result.json'
        incremental = manifest['managed']['mode'] == 'incremental'
        backup = backup_incremental(output, manifest['managed']) if incremental else None
        if frozen.is_file():
            result = read_json(frozen)
        else:
            if staging.exists():
                shutil.rmtree(directory(staging))
            staging.mkdir()
            result = read_json(run / 'prepared.json')
            render_run(args, result, staging, output)
        if main_hash(output) != result['committed_hash']:
            verify_sources(manifest, result)
        if not incremental:
            publish_full(run, staging, output, result)
            verify_workbook(safe_evidence(output, WORKBOOK), output, result)
            verify_page(output, (output / WORKBOOK).read_bytes(), result)
            response = {**report(result), **({'backup': result['backup']} if 'backup' in result else {})}
        else:
            publish_incremental(staging, output, result)
            moved, failed = move_processed(source, result)
            response = {**report(result), 'backup': str(backup), 'archived': moved, 'archive_failures': failed}
        if (run / 'copy_failures.json').is_file():
            response['copy_failures'] = read_json(run / 'copy_failures.json')
        try:
            shutil.rmtree(directory(run))
        except OSError as error:
            response['cleanup_warning'] = str(error)
        return response


def main():
    sys.stdout.reconfigure(encoding='utf-8')
    sys.stderr.reconfigure(encoding='utf-8')
    parser = argparse.ArgumentParser(description='从用户指定的文件夹开始发票整理')
    parser.add_argument('input', type=Path)
    parser.add_argument('--workspace-root', type=Path)
    parser.add_argument('--replace-full', action='store_true', help='用户已明确要求重做完整整理，提交时备份旧结果')
    parser.add_argument('--restart', action='store_true', help='原件已变化时重新扫描尚未提交的任务')
    args = parser.parse_args()
    try:
        print(json.dumps(start(args), ensure_ascii=False, indent=2))
    except (OSError, ValueError, KeyError, TypeError) as error:
        parser.exit(1, f'发票整理失败：{error}\n')


if __name__ == '__main__':
    main()
