"""Create independent task directories and verify copies of their original files."""

import shutil

from invoice import digest, excel_lock_file, is_redirect


def initialize(root, source, input_name, incremental_name, output_name):
    sequence = 1
    while True:
        task = root / (source.name if sequence == 1 else f'{source.name}_{sequence:02}')
        try:
            task.mkdir()
            break
        except FileExistsError:
            sequence += 1
    failures = []

    def copy(folder, target):
        try:
            paths = sorted(folder.iterdir())
        except OSError as error:
            failures.append({'source': folder.relative_to(source).as_posix(), 'reason': str(error)})
            return
        for path in paths:
            destination = target / path.name
            created = False
            try:
                if is_redirect(path):
                    raise ValueError('符号链接或重解析点，未跟随')
                if path.is_dir():
                    destination.mkdir()
                    copy(path, destination)
                    continue
                if not path.is_file():
                    raise ValueError('无法作为普通文件访问')
                if excel_lock_file(path):
                    continue
                fingerprint = digest(path)
                with path.open('rb') as original, destination.open('xb') as duplicate:
                    created = True
                    shutil.copyfileobj(original, duplicate)
                shutil.copystat(path, destination)
                if digest(destination) != fingerprint or digest(path) != fingerprint:
                    raise ValueError('复制内容与原件不符，或原件在复制时发生变化')
            except (OSError, ValueError) as error:
                if created:
                    destination.unlink()
                failures.append({'source': path.relative_to(source).as_posix(), 'reason': str(error)})

    for name in (input_name, incremental_name, output_name):
        (task / name).mkdir()
    copy(source, task / input_name)
    return task, failures
