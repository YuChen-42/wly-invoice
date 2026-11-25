"""Bootstrap and reuse the virtual environment owned by the configured root."""

import os
from contextlib import contextmanager
from pathlib import Path
import shutil
import subprocess
import sys


REQUIREMENTS = Path(__file__).resolve().parents[1] / 'requirements.txt'
# Run against the environment being checked, including pip's requirement parser.
CHECK = r"""
from importlib import import_module
from importlib.metadata import PackageNotFoundError, version
from pathlib import Path
import sys
from pip._vendor.packaging.requirements import Requirement

if sys.version_info < (3, 11) or Path(sys.prefix).resolve() != Path(sys.argv[1]).resolve():
    raise SystemExit('解释器版本或虚拟环境路径无效')
modules = dict(xlsxwriter='xlsxwriter', pillow='PIL', **{'pillow-heif': 'pillow_heif'})
missing = []
for line in Path(sys.argv[2]).read_text(encoding='utf-8').splitlines():
    if not line.strip() or line.lstrip().startswith('#'):
        continue
    requirement = Requirement(line)
    try:
        if version(requirement.name) not in requirement.specifier:
            missing.append(line)
            continue
        import_module(modules.get(requirement.name.lower(), requirement.name))
    except PackageNotFoundError:
        missing.append(line)
if missing:
    print('\n'.join(missing))
    raise SystemExit(4)
"""


@contextmanager
def exclusive(path):
    with path.open('a+b') as stream:
        stream.seek(0)
        if os.name == 'nt':
            import msvcrt

            try:
                msvcrt.locking(stream.fileno(), msvcrt.LK_NBLCK, 1)
            except OSError as error:
                raise ValueError('另一项发票整理操作正在运行，请稍后重试') from error
        else:
            import fcntl

            fcntl.flock(stream, fcntl.LOCK_EX | fcntl.LOCK_NB)
        yield


def check(python, env):
    result = subprocess.run([str(python), '-I', '-X', 'utf8', '-c', CHECK, str(env), str(REQUIREMENTS)],
                            capture_output=True, text=True, encoding='utf-8')
    if result.returncode not in (0, 4):
        raise ValueError(f'共享 Python 环境损坏：{python}\n{result.stderr.strip()}')
    return result.stdout.splitlines() if result.returncode else []


def ensure(root):
    env = root / '.venv'
    python = env / ('Scripts/python.exe' if os.name == 'nt' else 'bin/python')
    if env.is_symlink() or env.resolve() != env:
        raise ValueError(f'共享环境目录不能经过链接：{env}')
    if not env.exists():
        if sys.version_info < (3, 11):
            raise ValueError('需要系统 Python 3.11 或更新版本')
        try:
            subprocess.run([sys.executable, '-I', '-X', 'utf8', '-m', 'venv', str(env)], check=True, stdout=sys.stderr)
        except subprocess.CalledProcessError as error:
            # Only this invocation created the environment. Permit a clean retry.
            if env.is_dir() and env.resolve() == env:
                shutil.rmtree(env)
            raise ValueError(f'创建共享 Python 环境失败：{env}') from error
    if not python.is_file() or not (env / 'pyvenv.cfg').is_file():
        raise ValueError(f'共享 Python 环境损坏：{env}')
    missing = check(python, env)
    if missing:
        try:
            subprocess.run([str(python), '-I', '-X', 'utf8', '-m', 'pip', 'install', *missing],
                           check=True, stdout=sys.stderr)
        except subprocess.CalledProcessError as error:
            raise ValueError(f'共享 Python 环境依赖安装失败：{env}') from error
        if check(python, env):
            raise ValueError(f'共享 Python 环境依赖校验失败：{env}')
    return python
