"""Stage, validate and atomically promote a Windows release."""

import argparse
import ast
from contextlib import contextmanager
import hashlib
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import time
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
OPTIONAL_MODULES = (
    'rapidocr', 'onnxruntime', 'cv2', 'numpy', 'PIL', 'pyclipper', 'yaml', 'shapely',
    'tqdm', 'coloredlogs', 'colorlog', 'flatbuffers', 'humanfriendly', 'omegaconf',
    'mpmath', 'protobuf', 'sympy', 'pypdf', 'pypdfium2', 'openpyxl', 'xlrd',
    'mammoth', 'cobble', 'et_xmlfile', 'lxml',
)
OPTIONAL_COMPONENTS = {
    'ocr': ('requirements-ocr.txt', 'TabEx-component-ocr.zip'),
    'documents': ('requirements-preview.txt', 'TabEx-component-documents.zip'),
}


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
    """Replace the items of a build (TabEx.exe and TabEx_internal) inside output, restoring them on failure.

    Everything else in output, such as the user's TabEx_config/ and TabEx_logs/ kept next to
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


def _running_program_pids(executable, output):
    """Processes started from the program being replaced, except the recorder that is paused automatically."""
    import win32process
    if str(ROOT) not in sys.path:
        sys.path.insert(0, str(ROOT))
    from tabexplorer import worktime
    wanted = os.path.normcase(os.path.abspath(executable))
    agent = worktime.find_agent(output)
    ignored = {os.getpid(), worktime.window_pid(agent) if agent else 0}
    return [pid for pid in win32process.EnumProcesses()
            if pid not in ignored and os.path.normcase(worktime.process_path(pid)) == wanted]


def wait_until_closed(executable, output, timeout=300):
    """Ask for TabEx to be closed before its files are replaced; continue as soon as it exits."""
    pids = _running_program_pids(executable, output)
    if not pids:
        return
    print(f'\n*** TabEx is running (PID {", ".join(map(str, pids))}). Close all TabEx windows; '
          f'the build continues automatically (waiting up to {timeout} s). ***\n', flush=True)
    deadline = time.monotonic() + timeout
    while pids and time.monotonic() < deadline:
        time.sleep(1)
        pids = _running_program_pids(executable, output)
    if pids:
        raise RuntimeError(f'TabEx is still running (PID {", ".join(map(str, pids))}). '
                           'Close all TabEx windows and build again; the existing program was not changed.')
    print('TabEx closed; continuing.', flush=True)


@contextmanager
def _worktime_agent_paused(output):
    """The work-hours recorder runs from the installed files; pause it while they are replaced."""
    if str(ROOT) not in sys.path:
        sys.path.insert(0, str(ROOT))
    from tabexplorer import worktime
    executable = Path(output) / 'TabEx.exe'
    running = worktime.agent_executable(output)
    paused = (bool(running) and os.path.normcase(running) == os.path.normcase(executable)
              and worktime.stop_agent(output))
    try:
        yield
    finally:
        if paused:
            worktime.launch_agent([str(executable), worktime.AGENT_ARGUMENT])


def create_archive(directory, archive, name):
    """Zip a folder so that extracting it recreates a folder called name (distribution package)."""
    directory = Path(directory)
    with zipfile.ZipFile(archive, 'w', zipfile.ZIP_DEFLATED, compresslevel=6) as package:
        for path in sorted(directory.rglob('*')):
            package.write(path, (Path(name) / path.relative_to(directory)).as_posix())
    return Path(archive)


def _read_app_version(root):
    source = (Path(root) / 'TabEx.py').read_text(encoding='utf-8-sig')
    for line in source.splitlines():
        if line.startswith('APP_VERSION = '):
            version = ast.literal_eval(line.split('=', 1)[1].strip())
            if isinstance(version, str) and version:
                return version
    raise ValueError('APP_VERSION was not found in TabEx.py.')


def _retry_locked_removal(function, path, exc_info):
    error = exc_info[1]
    if function not in (os.unlink, os.rmdir) or getattr(error, 'winerror', None) not in (32, 33):
        raise error.with_traceback(exc_info[2])
    for attempt in range(9):
        time.sleep(0.25 * (attempt + 1))
        try:
            function(path)
            return
        except OSError as error:
            if getattr(error, 'winerror', None) not in (32, 33) or attempt == 8:
                raise


def _remove_component_payload(payload):
    shutil.rmtree(payload, onerror=_retry_locked_removal)


@contextmanager
def _build_staging(root):
    stage = Path(tempfile.mkdtemp(prefix='.tabex-build-', dir=root))
    try:
        yield stage
    finally:
        try:
            shutil.rmtree(stage, onerror=_retry_locked_removal)
        except OSError as error:
            print(f'WARNING: Could not remove build staging directory {stage}: {error}\n'
                  'Close programs using its files and remove it manually when no longer needed.',
                  flush=True)


def build_optional_components(root, destination, run=None):
    """Build version-matched, independently installable runtime component archives."""
    root = Path(root).resolve()
    destination = Path(destination).resolve()
    destination.mkdir(parents=True, exist_ok=True)
    run = run or subprocess.run
    app_version = _read_app_version(root)
    manifest = {'app_version': app_version, 'components': {}}
    for component_id, (requirements_file, asset_name) in OPTIONAL_COMPONENTS.items():
        payload = destination / f'{component_id}-payload'
        site_packages = payload / 'site-packages'
        site_packages.mkdir(parents=True)
        run([sys.executable, '-X', 'utf8', '-m', 'pip', '--isolated', 'install', '--no-user',
             '--no-compile', '--target', str(site_packages), '-r',
             str(root / 'requirements' / requirements_file)], cwd=root, check=True)
        (payload / 'component.json').write_text(json.dumps({
            'id': component_id,
            'app_version': app_version,
        }, ensure_ascii=False, indent=2), encoding='utf-8')
        archive = destination / asset_name
        with zipfile.ZipFile(archive, 'w', zipfile.ZIP_DEFLATED, compresslevel=6) as package:
            for path in sorted(payload.rglob('*')):
                if path.is_file():
                    package.write(path, path.relative_to(payload).as_posix())
        hasher = hashlib.sha256()
        with archive.open('rb') as package:
            for block in iter(lambda: package.read(1024 * 1024), b''):
                hasher.update(block)
        manifest['components'][component_id] = {
            'asset': asset_name,
            'size': archive.stat().st_size,
            'sha256': hasher.hexdigest(),
        }
        _remove_component_payload(payload)
    manifest_path = destination / 'TabEx-components.json'
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    return manifest_path


def build(root=ROOT, install=True, output=None, run=None, verify=None, onefile=False, include_components=False,
          tests=True, smoke_seconds=10, smoke_tabs=10):
    """Build a release.

    By default TabEx.exe and its TabEx_internal folder are placed directly in output (the project
    root unless given), where the program starts without any unpacking, together with
    TabEx.zip for sharing. onefile produces only a single EXE (output is that file), which
    unpacks the core application into the temporary directory on every launch."""
    root = Path(root).resolve()
    if onefile:
        output = Path(output).resolve() if output else root / 'TabEx.exe'
    else:
        output = Path(output).resolve() if output else root
    run = run or subprocess.run
    verify = verify or validate
    installed = output if onefile else output / 'TabEx.exe'
    wait_until_closed(installed, output)
    python = [sys.executable, '-X', 'utf8']
    if install:
        run(python + ['-m', 'pip', 'install', '-r', str(root / 'requirements' / 'requirements-build.txt')],
            cwd=root, check=True)
    if tests:
        run(python + ['-W', 'ignore::DeprecationWarning', '-m', 'unittest', 'discover', '-s', 'tests'],
            cwd=root, check=True)
    bundled_tools = [root / 'tools' / name for name in ('es.exe', 'rg.exe')]
    for tool in bundled_tools:
        if not tool.is_file():
            raise FileNotFoundError(f'Bundled tool not found: {tool}')
    runtime_binaries = collect_msvc_runtime()
    with _build_staging(root) as stage:
        command = python + [
            '-m', 'PyInstaller', '--noconfirm', '--clean', '--onefile' if onefile else '--onedir', '--windowed',
            '--name', 'TabEx', '--distpath', str(stage / 'dist'),
            '--workpath', str(stage / 'work'), '--specpath', str(stage),
            '--add-data', str(root / 'icons') + ';icons',
            '--collect-submodules', 'pygments.lexers',
            '--hidden-import', 'xml.dom.minidom',
            '--hidden-import', 'xml.dom.expatbuilder',
            '--runtime-hook', str(root / 'tools' / 'pyi_rth_ocr.py'),
        ]
        if not onefile:
            command.extend(['--contents-directory', 'TabEx_internal'])
        command.extend(arg for package in OPTIONAL_MODULES
                       for arg in ('--exclude-module', package))
        command.extend(('--copy-metadata', 'pygments'))
        command.extend(arg for source, destination in runtime_binaries
                       for arg in ('--add-binary', str(source) + ';' + destination))
        command.extend(arg for tool in bundled_tools for arg in ('--add-data', str(tool) + ';tools'))
        icon = root / 'icons' / 'TabEx.ico'
        if icon.exists():
            command.extend(['--icon', str(icon)])
        run(command + [str(root / 'TabEx.py')], cwd=root, check=True)
        candidate = stage / 'dist' / 'TabEx'
        executable = candidate.with_suffix('.exe') if onefile else candidate / 'TabEx.exe'
        if not executable.is_file():
            raise FileNotFoundError(executable)
        component_candidates = None
        if include_components:
            component_candidates = stage / 'optional-components'
            build_optional_components(root, component_candidates, run=run)
        candidate_archive = None
        if not onefile:
            # Zip before validation so the package holds exactly the files that were built.
            candidate_archive = create_archive(candidate, stage / 'package.zip', 'TabEx')
        report = root / 'artifacts' / 'release-runtime.json'
        result = verify([str(executable)], report, seconds=smoke_seconds, tabs=smoke_tabs)
        if not result.get('ok') or not result.get('frozen'):
            raise RuntimeError('Packaged runtime validation did not pass')
        if component_candidates is not None:
            component_output = root / 'artifacts' / 'optional-components'
            component_output.mkdir(parents=True, exist_ok=True)
            promote_files(component_candidates, component_output, stage / 'previous-components')
        wait_until_closed(installed, output)  # it may have been opened again while building
        if onefile:
            output.parent.mkdir(parents=True, exist_ok=True)
            os.replace(executable, output)
        else:
            output.mkdir(parents=True, exist_ok=True)
            os.replace(candidate_archive, candidate / 'TabEx.zip')
            with _worktime_agent_paused(output):
                promote_files(candidate, output, stage / 'previous')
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
                        help='folder for TabEx.exe, TabEx_internal and TabEx.zip (the EXE file with --onefile)')
    parser.add_argument('--onefile', action='store_true',
                        help='single EXE that unpacks to the temp directory on every launch (no TabEx_internal, no zip)')
    parser.add_argument('--quick', action='store_true',
                        help='daily build: skip dependency install, unit tests and release signing; '
                             'keep a short native smoke check before replacing the program')
    options = parser.parse_args()
    quick = options.quick
    try:
        if quick:
            output = build(install=False, output=options.output, onefile=options.onefile,
                           tests=False, smoke_seconds=3, smoke_tabs=3)
        else:
            output = build(install=not options.skip_install, output=options.output, onefile=options.onefile)
    except subprocess.CalledProcessError as error:
        step = next((name for name, marker in (('unit tests', 'unittest'), ('PyInstaller packaging', 'PyInstaller'),
                                               ('dependency installation', 'pip'))
                     if marker in ' '.join(map(str, error.cmd))), 'a build step')
        report(False, [f'{step} failed (exit code {error.returncode}); see the messages above.',
                       'Check the output and any rollback errors before using the release.'])
        return 1
    except Exception as error:
        report(False, [f'{type(error).__name__}: {error}',
                       'Check the output and any rollback errors before using the release.'])
        return 1
    signed = _sign_if_possible(output) if not options.onefile and not quick else None
    summary = ('Quick build: packaging and native smoke check passed (unit tests skipped; '
               'run 3_release.bat before publishing).' if quick else
               'Tests, packaging and runtime validation all passed.')
    if options.onefile:
        report(True, [summary, f'Single EXE: {output}'])
    else:
        report(True, [summary,
                      f'Program : {output / "TabEx.exe"}  (with the TabEx_internal folder next to it)',
                      f'Package : {output / "TabEx.zip"}  (share this file)',
                      f'Signed release: {signed}' if signed else
                      'Signed release: skipped (quick build)' if quick else
                      'Signed release: skipped (no signing key; see docs/RELEASING.md)'])
    return 0


def _sign_if_possible(output):
    """Sign TabEx.zip into artifacts/release when the publisher's key is available."""
    if __package__:
        from . import release
    else:
        import release
    if not os.environ.get('TABEX_SIGNING_KEY') and not release.DEFAULT_KEY.is_file():
        return None
    try:
        version = release.read_version(ROOT)
        return release.sign_release(Path(output) / 'TabEx.zip', ROOT / 'artifacts' / 'release',
                                    release.load_seed(), version, f'v{version}')
    except (SystemExit, Exception) as error:
        print(f'WARNING: release signing failed: {error}', flush=True)
        return None


if __name__ == '__main__':
    sys.exit(main())