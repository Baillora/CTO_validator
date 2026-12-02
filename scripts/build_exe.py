"""Сборка Windows EXE и портативных архивов для обоих вариантов."""
import argparse
from importlib.util import find_spec
from pathlib import Path
import subprocess
import sys
import sysconfig
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, ZipFile

from PyInstaller.archive.readers import CArchiveReader


ROOT = Path(__file__).resolve().parents[1]
DIST = ROOT / 'dist'
PORTABLE_FILES = (
    'LICENSE',
    'README.md',
    'docs/images/sto-main-window.png',
    'bib_input.json.example',
    'project_info.json.example',
    'title_info.json.example',
    'figure_layout.json.example',
    'install_cli.bat',
    'scripts/install_cli.bat',
    'scripts/setup_cli.py',
    'scripts/prepare_project_frame.py',
    'scripts/run_word_tests.py',
)


def verify_cli_archive(executable):
    archive = CArchiveReader(str(executable))
    names = list(archive.toc)
    for name, entry in archive.toc.items():
        if entry[-1] == 'z':
            names.extend(archive.open_embedded_archive(name).toc)
    for name in names:
        filename = name.replace('\\', '/').rsplit('/', 1)[-1].lower()
        if filename.startswith(('pyside6', 'shiboken6', 'qt6', 'libqt6', 'sto.gui')):
            raise RuntimeError(f'В консольную сборку попал графический компонент {name}')


def build(variant):
    name = 'sto-cli' if variant == 'cli' else 'sto'
    command = [
        sys.executable, '-m', 'PyInstaller',
        '--noconfirm', '--onefile', '--console',
        '--name', name,
        '--icon', 'sto/assets/sto.ico',
        '--collect-all', 'docx',
        '--hidden-import', 'win32com.client',
        '--hidden-import', 'pythoncom',
        '--add-data', 'templates:templates',
        '--add-data', 'sto/assets:sto/assets',
        '--add-data', '.version:.',
    ]
    if variant == 'cli':
        command.extend([
            '--exclude-module', 'sto.gui',
            '--exclude-module', 'PySide6',
            '--exclude-module', 'shiboken6',
            'main_cli.py',
        ])
    else:
        command.extend([
            '--collect-submodules', 'sto',
            '--copy-metadata', 'PySide6-Essentials',
            '--copy-metadata', 'shiboken6',
            'main.py',
        ])

    subprocess.run(command, cwd=ROOT, check=True)
    executable = DIST / f'{name}.exe'
    if variant == 'cli':
        verify_cli_archive(executable)
    return executable


def write_portable_zip(executable, version):
    output = DIST / f'{executable.stem}-v{version}-windows-x64.zip'
    files = [ROOT / name for name in PORTABLE_FILES]
    files.extend(sorted((ROOT / 'docs').rglob('*.md')))
    with TemporaryDirectory(dir=DIST) as directory:
        archive = Path(directory) / output.name
        with ZipFile(archive, 'w', compression=ZIP_DEFLATED) as package:
            package.write(executable, executable.name)
            for path in files:
                package.write(path, path.relative_to(ROOT).as_posix())
        archive.replace(output)
    return output


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('variant', nargs='?', choices=('cli', 'gui', 'both'), default='gui', type=str.lower)
    args = parser.parse_args()
    if sysconfig.get_platform() != 'win-amd64':
        parser.error('Для сборки EXE нужен 64-разрядный Python для Windows x64')
    if args.variant in ('gui', 'both') and find_spec('PySide6') is None:
        parser.error('Установите зависимости GUI командой python -m pip install ".[gui]"')

    version = (ROOT / '.version').read_text(encoding='utf-8').strip()
    variants = ('cli', 'gui') if args.variant == 'both' else (args.variant,)
    for variant in variants:
        executable = build(variant)
        archive = write_portable_zip(executable, version)
        print(f'Готово: {executable.relative_to(ROOT)} и {archive.relative_to(ROOT)}', flush=True)


if __name__ == '__main__':
    main()
