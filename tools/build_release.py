"""Stage, validate and atomically promote a Windows release."""

import argparse
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import zipfile

if __package__:
    from .validate_runtime import validate
else:
    from validate_runtime import validate


ROOT = Path(__file__).resolve().parents[1]
MSVC_DLLS = (
    'msvcp140.dll', 'msvcp140_1.dll', 'msvcp140_2.dll',
    'msvcp140_atomic_wait.dll', 'msvcp140_codecvt_ids.dll',
    'vcruntime140.dll', 'vcruntime140_1.dll', 'concrt140.dll',
)


def collect_msvc_runtime(directory=None):
    import pefile

    directory = Path(directory) if directory else Path(os.environ['SystemRoot']) / 'System32'
    binaries = []
    for name in MSVC_DLLS:
        path = directory / name
        if not path.is_file():
            raise RuntimeError(f'Missing {path}. Install Microsoft Visual C++ 2015-2022 '
                               'Redistributable x64 (14.42 or newer) before building.')
        with pefile.PE(str(path)) as image:
            versions = getattr(image, 'VS_FIXEDFILEINFO', [])
            version = ((versions[0].FileVersionMS >> 16, versions[0].FileVersionMS & 0xffff)
                       if versions else (0, 0))
            if image.FILE_HEADER.Machine != 0x8664 or version < (14, 42):
                raise RuntimeError(f'{path} must be an x64 Visual C++ runtime DLL, version 14.42 '
                                   'or newer. Update Microsoft Visual C++ Redistributable x64.')
        # Explicit inputs take precedence over Qt's older DLLs, including its private copies.
        binaries.extend((path, destination) for destination in ('.', r'PyQt5\Qt5\bin'))
    return binaries


def promote_files(candidate, output, backup):
    """Replace the items of a build (TabExplorer.exe and _internal) inside output, restoring them on failure.

    Everything else in output, such as the user's config/ and logs/ that the program keeps next to
    its EXE, is left alone. backup must be an unused path on the same drive."""
    backup.mkdir(parents=True)
    attempted = []
    try:
        for item in candidate.iterdir():
            attempted.append(item.name)
            target = output / item.name
            if target.exists():
                os.replace(target, backup / item.name)
            os.replace(item, target)
    except BaseException:
        for name in attempted:
            target = output / name
            if (backup / name).exists():
                if target.exists():
                    shutil.rmtree(target, ignore_errors=True) if target.is_dir() else target.unlink()
                os.replace(backup / name, target)
            elif target.exists() and not (candidate / name).exists():
                shutil.rmtree(target, ignore_errors=True) if target.is_dir() else target.unlink()
        raise


def create_archive(directory, archive, name):
    """Zip a folder so that extracting it recreates a folder called name (distribution package)."""
    directory = Path(directory)
    with zipfile.ZipFile(archive, 'w', zipfile.ZIP_DEFLATED, compresslevel=6) as package:
        for path in sorted(directory.rglob('*')):
            package.write(path, (Path(name) / path.relative_to(directory)).as_posix())
    return Path(archive)


def build(root=ROOT, install=True, output=None, run=None, verify=None, onefile=False):
    """Build a release.

    By default TabExplorer.exe and its _internal folder are placed directly in output (the project
    root unless given), where the program starts without any unpacking, together with
    TabExplorer.zip for sharing. onefile produces only a single EXE (output is that file), which
    unpacks about 340 MB into the temporary directory on every launch."""
    root = Path(root).resolve()
    if onefile:
        output = Path(output).resolve() if output else root / 'TabExplorer.exe'
    else:
        output = Path(output).resolve() if output else root
    archive_output = output / 'TabExplorer.zip'
    run = run or subprocess.run
    verify = verify or validate
    python = [sys.executable, '-X', 'utf8']
    if install:
        run(python + ['-m', 'pip', 'install', '-r', str(root / 'requirements' / 'requirements-build.txt')],
            cwd=root, check=True)
    run(python + ['-W', 'ignore::DeprecationWarning', '-m', 'unittest', 'discover', '-s', 'tests'],
        cwd=root, check=True)
    bundled_tools = [root / 'tools' / name for name in ('es.exe', 'rg.exe')]
    for tool in bundled_tools:
        if not tool.is_file():
            raise FileNotFoundError(f'Bundled tool not found: {tool}')
    runtime_binaries = collect_msvc_runtime()
    with tempfile.TemporaryDirectory(prefix='.tabex-build-', dir=root) as temporary:
        stage = Path(temporary)
        command = python + [
            '-m', 'PyInstaller', '--noconfirm', '--clean', '--onefile' if onefile else '--onedir', '--windowed',
            '--name', 'TabExplorer', '--distpath', str(stage / 'dist'),
            '--workpath', str(stage / 'work'), '--specpath', str(stage),
            '--add-data', str(root / 'icons') + ';icons',
            '--collect-data', 'rapidocr',
            '--collect-submodules', 'rapidocr.inference_engine.onnxruntime',
            '--collect-submodules', 'pygments.lexers',
            '--runtime-hook', str(root / 'tools' / 'pyi_rth_ocr.py'),
        ]
        command.extend(arg for package in ('pypdfium2', 'pypdf', 'openpyxl', 'et-xmlfile', 'xlrd', 'pygments', 'mammoth', 'cobble')
                       for arg in ('--copy-metadata', package))
        command.extend(arg for source, destination in runtime_binaries
                       for arg in ('--add-binary', str(source) + ';' + destination))
        command.extend(arg for tool in bundled_tools for arg in ('--add-data', str(tool) + ';tools'))
        icon = root / 'icons' / 'TabExplorer.ico'
        if icon.exists():
            command.extend(['--icon', str(icon)])
        run(command + [str(root / 'TabEx.py')], cwd=root, check=True)
        candidate = stage / 'dist' / 'TabExplorer'
        executable = candidate.with_suffix('.exe') if onefile else candidate / 'TabExplorer.exe'
        if not executable.is_file():
            raise FileNotFoundError(executable)
        candidate_archive = None
        if not onefile:
            # Zip before validation so the package holds exactly the files that were built.
            candidate_archive = create_archive(candidate, stage / 'package.zip', 'TabExplorer')
        report = root / 'artifacts' / 'release-runtime.json'
        result = verify([str(executable)], report, seconds=10, tabs=10)
        if not result.get('ok') or not result.get('frozen') or not result.get('ocr', {}).get('ok'):
            raise RuntimeError('Packaged runtime/OCR validation did not pass')
        if onefile:
            output.parent.mkdir(parents=True, exist_ok=True)
            os.replace(executable, output)
        else:
            output.mkdir(parents=True, exist_ok=True)
            promote_files(candidate, output, stage / 'previous')
            os.replace(candidate_archive, archive_output)
    return output


def report(success, lines):
    bar = '=' * 64
    print(f'\n{bar}\n BUILD {"SUCCEEDED" if success else "FAILED"}')
    for line in lines:
        print(f' {line}')
    print(bar, flush=True)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--skip-install', action='store_true')
    parser.add_argument('--output', type=Path,
                        help='folder for TabExplorer.exe, _internal and TabExplorer.zip (the EXE file with --onefile)')
    parser.add_argument('--onefile', action='store_true',
                        help='single EXE that unpacks to the temp directory on every launch (no _internal, no zip)')
    options = parser.parse_args()
    try:
        output = build(install=not options.skip_install, output=options.output, onefile=options.onefile)
    except subprocess.CalledProcessError as error:
        step = next((name for name, marker in (('unit tests', 'unittest'), ('PyInstaller packaging', 'PyInstaller'),
                                               ('dependency installation', 'pip'))
                     if marker in ' '.join(map(str, error.cmd))), 'a build step')
        report(False, [f'{step} failed (exit code {error.returncode}); see the messages above.',
                       'The previous release was not replaced.'])
        return 1
    except Exception as error:
        report(False, [f'{type(error).__name__}: {error}', 'The previous release was not replaced.'])
        return 1
    if options.onefile:
        report(True, ['Tests, packaging and runtime validation all passed.', f'Single EXE: {output}'])
    else:
        report(True, ['Tests, packaging and runtime validation all passed.',
                      f'Program : {output / "TabExplorer.exe"}  (with the _internal folder next to it)',
                      f'Package : {output / "TabExplorer.zip"}  (share this file)'])
    return 0


if __name__ == '__main__':
    sys.exit(main())