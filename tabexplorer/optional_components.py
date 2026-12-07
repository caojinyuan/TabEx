"""Install and load optional runtime components."""

import hashlib
import importlib
import importlib.machinery
import json
import os
import platform
from pathlib import Path, PurePosixPath
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid
import zipfile

from .optional_wheels import LOCKED_WHEELS
from .paths import get_app_base_dir

MAX_COMPONENT_DOWNLOAD = 1024 * 1024 * 1024
MAX_COMPONENT_EXPANDED = 2 * 1024 * 1024 * 1024
MAX_COMPONENT_FILES = 100000

COMPONENTS = {
    'ocr': {
        'name': '离线 OCR',
        'modules': ('rapidocr', 'onnxruntime', 'cv2', 'numpy'),
        'source_packages': ('rapidocr', 'onnxruntime'),
        'requirements': 'requirements-ocr.txt',
    },
    'documents': {
        'name': 'PDF / Office 文档预览',
        'modules': ('pypdf', 'pypdfium2', 'openpyxl', 'xlrd', 'mammoth'),
        'source_packages': ('pypdf', 'pypdfium2', 'openpyxl', 'xlrd', 'mammoth'),
        'requirements': 'requirements-preview.txt',
    },
}

_DLL_DIRECTORY_HANDLES = []
_ACTIVATED_COMPONENT_PATHS = set()
_COMPONENT_ERRORS = {}


def _component_root():
    override = os.environ.get('TABEX_COMPONENTS_DIR')
    if override:
        return Path(override).expanduser().resolve()
    return Path(get_app_base_dir()) / 'TabEx_components'


def _legacy_component_root():
    local_app_data = os.environ.get('LOCALAPPDATA')
    if local_app_data:
        return Path(local_app_data) / 'TabEx' / 'components'
    return Path(tempfile.gettempdir()) / 'TabEx' / 'components'


def _component_directory(component_id):
    if component_id not in COMPONENTS:
        raise ValueError(f'Unknown optional component: {component_id}')
    return _component_root() / component_id


def _pending_removal_path(component_id):
    return _component_root() / f'.{component_id}.remove'


def component_removal_pending(component_id):
    if component_id not in COMPONENTS:
        raise ValueError(f'Unknown optional component: {component_id}')
    return _pending_removal_path(component_id).is_file()


def component_error(component_id):
    if component_id not in COMPONENTS:
        raise ValueError(f'Unknown optional component: {component_id}')
    return _COMPONENT_ERRORS.get(component_id, '')


def _source_component_available(component_id):
    return all(importlib.machinery.PathFinder.find_spec(name) is not None
               for name in COMPONENTS[component_id]['modules'])


def _package_payload_present(site_packages, module_name):
    module_path = site_packages.joinpath(*module_name.split('.'))
    return (module_path.is_dir() or module_path.with_suffix('.py').is_file()
            or any(site_packages.glob(module_name + '.*.pyd')))


def _component_payload_present(directory, component_id):
    try:
        metadata = json.loads((directory / 'component.json').read_text(encoding='utf-8'))
    except (OSError, ValueError):
        return False
    site_packages = directory / 'site-packages'
    return (isinstance(metadata, dict) and metadata.get('id') == component_id and site_packages.is_dir()
            and all(_package_payload_present(site_packages, name)
                    for name in COMPONENTS[component_id]['modules']))


def component_installed(component_id):
    directory = _component_directory(component_id)
    if getattr(sys, 'frozen', False):
        return (not _pending_removal_path(component_id).exists()
                and _component_payload_present(directory, component_id))
    return _source_component_available(component_id)


def _legacy_migration_marker(component_id):
    return _component_root() / f'.{component_id}.legacy-migrated'


def _rename_migrated_component(source, destination):
    for attempt in range(40):
        try:
            os.rename(source, destination)
            return
        except OSError as error:
            if getattr(error, 'winerror', None) not in (5, 32, 33) or attempt == 39:
                raise
            time.sleep(min(2.0, 0.25 * (attempt + 1)))


def _migrate_legacy_component(component_id):
    if os.environ.get('TABEX_COMPONENTS_DIR'):
        return
    root = _component_root()
    destination = root / component_id
    marker = _legacy_migration_marker(component_id)
    if marker.exists() or destination.exists() or _pending_removal_path(component_id).exists():
        return
    portable_root = Path(get_app_base_dir()) / 'components'
    if ((portable_root / f'.{component_id}.remove').exists()
            or ((portable_root / f'.{component_id}.legacy-migrated').exists()
                and not (portable_root / component_id).exists())):
        root.mkdir(parents=True, exist_ok=True)
        marker.touch(exist_ok=True)
        return
    legacy_root = portable_root if (portable_root / component_id).is_dir() else _legacy_component_root()
    source = legacy_root / component_id
    if (legacy_root / f'.{component_id}.remove').exists() or not source.is_dir():
        return
    if not _component_payload_present(source, component_id):
        raise ValueError(f'Legacy {component_id} component is incomplete: {source}')
    root.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=f'.{component_id}-migrate-', dir=root) as temporary:
        staged = Path(temporary) / component_id
        shutil.copytree(source, staged)
        if not _component_payload_present(staged, component_id):
            raise ValueError(f'Copied {component_id} component is incomplete: {staged}')
        try:
            _rename_migrated_component(staged, destination)
        except FileExistsError:
            if not _component_payload_present(destination, component_id):
                raise
    marker.touch(exist_ok=True)


def activate_optional_component_paths():
    """Expose installed frozen-build packages and their native DLL directories."""
    if not getattr(sys, 'frozen', False):
        return
    migration_errors = {}
    for component_id in COMPONENTS:
        pending_removal = _pending_removal_path(component_id)
        if pending_removal.exists():
            try:
                directory = _component_directory(component_id)
                if directory.exists():
                    shutil.rmtree(directory, ignore_errors=False)
                pending_removal.unlink()
            except OSError as error:
                _COMPONENT_ERRORS[component_id] = str(error) or type(error).__name__
                continue
        try:
            _migrate_legacy_component(component_id)
        except (OSError, ValueError, shutil.Error) as error:
            migration_errors[component_id] = str(error) or type(error).__name__
            _COMPONENT_ERRORS[component_id] = migration_errors[component_id]
    for component_id in COMPONENTS:
        if not component_installed(component_id):
            continue
        site_packages = _component_directory(component_id) / 'site-packages'
        site_path = str(site_packages)
        if site_path not in sys.path:
            sys.path.insert(0, site_path)
        if component_id in _ACTIVATED_COMPONENT_PATHS:
            continue
        add_dll_directory = getattr(os, 'add_dll_directory', None)
        activation_error = ''
        if add_dll_directory is not None:
            dll_directories = {
                path.parent for path in site_packages.rglob('*')
                if path.is_file() and path.suffix.lower() in ('.dll', '.pyd')
            }
            for directory in sorted(dll_directories):
                try:
                    _DLL_DIRECTORY_HANDLES.append(add_dll_directory(str(directory)))
                except OSError as error:
                    activation_error = str(error) or type(error).__name__
        _ACTIVATED_COMPONENT_PATHS.add(component_id)
        if activation_error:
            _COMPONENT_ERRORS[component_id] = activation_error
        elif component_id not in migration_errors:
            _COMPONENT_ERRORS.pop(component_id, None)
        importlib.invalidate_caches()


def _app_version():
    from TabEx import APP_VERSION
    return APP_VERSION


def _notify(progress, message):
    if progress:
        progress(message)


def _validate_archive_member(info, destination, expanded_size):
    member_path = PurePosixPath(info.filename)
    if (member_path.is_absolute() or not member_path.parts
            or any(part in ('', '.', '..') for part in member_path.parts)
            or '\\' in info.filename or any(':' in part or part.rstrip(' .') != part
                                             for part in member_path.parts)):
        raise ValueError('Optional component archive contains an unsafe path.')
    mode = info.external_attr >> 16
    if mode & 0o170000 == 0o120000:
        raise ValueError('Optional component archive contains a symbolic link.')
    target = destination.joinpath(*member_path.parts).resolve()
    try:
        target.relative_to(destination.resolve())
    except ValueError as error:
        raise ValueError('Optional component archive contains an unsafe path.') from error
    expanded_size += info.file_size
    if expanded_size > MAX_COMPONENT_EXPANDED:
        raise ValueError('Optional component archive expands beyond the size limit.')
    return target, expanded_size


def _extract_wheel(archive_path, site_packages, totals):
    with zipfile.ZipFile(archive_path) as archive:
        members = archive.infolist()
        totals['files'] += len(members)
        if totals['files'] > MAX_COMPONENT_FILES:
            raise ValueError('Optional component archive contains too many files.')
        for info in members:
            _, totals['expanded'] = _validate_archive_member(info, site_packages, totals['expanded'])
            parts = PurePosixPath(info.filename).parts
            if parts[0].endswith('.data'):
                if len(parts) < 2:
                    continue
                if parts[1] in ('scripts', 'data', 'headers'):
                    continue
                if parts[1] not in ('purelib', 'platlib'):
                    raise ValueError('Optional component wheel has an unsupported data scheme.')
                parts = parts[2:]
                if not parts:
                    continue
            target = site_packages.joinpath(*parts)
            if info.is_dir():
                target.mkdir(parents=True, exist_ok=True)
                continue
            target.parent.mkdir(parents=True, exist_ok=True)
            with archive.open(info) as source, target.open('xb') as output:
                shutil.copyfileobj(source, output)


def _validate_component_payload(site_packages, component_id):
    if not all(_package_payload_present(site_packages, name)
               for name in COMPONENTS[component_id]['modules']):
        raise ValueError('Optional component archive is missing required packages.')
    if component_id == 'ocr':
        models = site_packages / 'rapidocr' / 'models'
        if any(not (models / name).is_file() for name in (
                'PP-OCRv6_det_small.onnx', 'PP-OCRv6_rec_small.onnx',
                'ch_ppocr_mobile_v2.0_cls_mobile.onnx')):
            raise ValueError('Optional OCR component is missing required offline models.')


def _trusted_wheel_url(url):
    parsed = urllib.parse.urlsplit(url)
    return (parsed.scheme == 'https' and parsed.netloc == 'files.pythonhosted.org'
            and not parsed.query and not parsed.fragment)


class _WheelRedirectHandler(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        if not _trusted_wheel_url(newurl):
            raise ValueError('Optional component download redirected to an untrusted URL.')
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def _open_wheel(request):
    return urllib.request.build_opener(_WheelRedirectHandler()).open(request, timeout=60)


def _install_frozen_component(component_id, progress):
    from .i18n import tr
    if (sys.platform != 'win32' or sys.implementation.name != 'cpython'
            or sys.version_info[:2] != (3, 13) or platform.machine().lower() not in ('amd64', 'x86_64')):
        raise RuntimeError(tr("此可选组件需要 Windows x64 和 CPython 3.13。"))
    wheels = LOCKED_WHEELS[component_id]
    total_size = sum(entry[2] for entry in wheels)
    if not wheels or total_size > MAX_COMPONENT_DOWNLOAD:
        raise ValueError('Optional component wheel lock is invalid.')
    root = _component_root()
    root.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=f'.{component_id}-install-', dir=root) as temporary:
        temporary = Path(temporary)
        staged = temporary / 'staged'
        site_packages = staged / 'site-packages'
        site_packages.mkdir(parents=True)
        component_name = tr(COMPONENTS[component_id]['name'])
        downloaded = 0
        totals = {'files': 0, 'expanded': 0}
        for filename, url, size, digest in wheels:
            if (not _trusted_wheel_url(url) or url.rsplit('/', 1)[-1] != filename
                    or Path(filename).name != filename or not filename.endswith('.whl')
                    or type(size) is not int or size <= 0 or size > MAX_COMPONENT_DOWNLOAD
                    or len(digest) != 64 or any(c not in '0123456789abcdef' for c in digest)):
                raise ValueError('Optional component wheel lock is invalid.')
            request = urllib.request.Request(url, headers={'User-Agent': f'TabEx/{_app_version()}'})
            archive_path = temporary / filename
            hasher = hashlib.sha256()
            wheel_size = 0
            try:
                with _open_wheel(request) as response, archive_path.open('wb') as output:
                    while True:
                        block = response.read(1024 * 1024)
                        if not block:
                            break
                        wheel_size += len(block)
                        downloaded += len(block)
                        if wheel_size > size:
                            raise ValueError(f'Downloaded wheel exceeds expected size: {filename}')
                        hasher.update(block)
                        output.write(block)
                        _notify(progress, tr("正在下载 {}… {}%").format(
                            component_name, downloaded * 100 // total_size))
            except urllib.error.URLError as error:
                raise RuntimeError(tr("从 PyPI 下载 {} 失败：{}").format(filename, error)) from error
            if wheel_size != size or hasher.hexdigest() != digest:
                raise ValueError(tr("依赖文件大小或 SHA-256 校验失败：{}").format(filename))
            _extract_wheel(archive_path, site_packages, totals)
            archive_path.unlink()
        _notify(progress, tr("正在校验并安装…"))
        _validate_component_payload(site_packages, component_id)
        (staged / 'component.json').write_text(json.dumps({
            'id': component_id, 'app_version': _app_version(), 'source': 'pypi-wheels',
        }, ensure_ascii=False), encoding='utf-8')
        destination = _component_directory(component_id)
        backup = root / f'.{component_id}-backup-{uuid.uuid4().hex}'
        if destination.exists():
            os.replace(destination, backup)
        try:
            os.replace(staged, destination)
            _pending_removal_path(component_id).unlink(missing_ok=True)
        except OSError as error:
            if backup.exists():
                try:
                    if destination.exists():
                        shutil.rmtree(destination)
                    os.replace(backup, destination)
                except OSError as rollback_error:
                    raise RuntimeError(f'Component installation failed; previous files remain at {backup}: '
                                       f'{rollback_error}') from error
            elif destination.exists():
                shutil.rmtree(destination)
            raise
        if backup.exists():
            shutil.rmtree(backup)


def install_component(component_id, progress=None):
    if component_id not in COMPONENTS:
        raise ValueError(f'Unknown optional component: {component_id}')
    if component_installed(component_id):
        from .i18n import tr
        _notify(progress, tr("{} 已安装。").format(tr(COMPONENTS[component_id]['name'])))
        return
    if getattr(sys, 'frozen', False):
        _install_frozen_component(component_id, progress)
        return

    requirements = Path(__file__).resolve().parents[1] / 'requirements' / COMPONENTS[component_id]['requirements']
    interpreter = Path(sys.executable)
    if interpreter.name.lower() == 'pythonw.exe':
        interpreter = interpreter.with_name('python.exe')
    from .i18n import tr
    _notify(progress, tr("正在安装 {}…").format(tr(COMPONENTS[component_id]['name'])))
    result = subprocess.run(
        [str(interpreter), '-m', 'pip', '--isolated', 'install', '--no-user', '-r', str(requirements)],
        cwd=str(requirements.parent.parent),
        capture_output=True,
        text=True,
        encoding='utf-8',
        errors='replace',
        check=False,
    )
    if result.returncode:
        details = (result.stderr or result.stdout).strip()
        raise RuntimeError(details or f'pip exited with code {result.returncode}.')
    importlib.invalidate_caches()
    if not _source_component_available(component_id):
        raise RuntimeError(f'{COMPONENTS[component_id]["name"]} installation completed but required modules are missing.')


def remove_component(component_id, progress=None):
    if component_id not in COMPONENTS:
        raise ValueError(f'Unknown optional component: {component_id}')
    if not getattr(sys, 'frozen', False):
        from .i18n import tr
        interpreter = Path(sys.executable)
        if interpreter.name.lower() == 'pythonw.exe':
            interpreter = interpreter.with_name('python.exe')
        _notify(progress, tr("正在卸载 {}…").format(tr(COMPONENTS[component_id]['name'])))
        result = subprocess.run(
            [str(interpreter), '-m', 'pip', '--isolated', 'uninstall', '-y',
             *COMPONENTS[component_id]['source_packages']],
            cwd=str(Path(__file__).resolve().parents[1]),
            capture_output=True, text=True, encoding='utf-8', errors='replace', check=False,
        )
        importlib.invalidate_caches()
        if result.returncode:
            details = (result.stderr or result.stdout).strip()
            raise RuntimeError(details or f'pip exited with code {result.returncode}.')
        if any(importlib.machinery.PathFinder.find_spec(name) is not None
               for name in COMPONENTS[component_id]['source_packages']):
            raise RuntimeError(tr("卸载后仍检测到组件，请检查其他 Python 包路径。"))
        return
    directory = _component_directory(component_id)
    if not directory.exists():
        return
    root = _component_root()
    root.mkdir(parents=True, exist_ok=True)
    if not os.environ.get('TABEX_COMPONENTS_DIR'):
        _legacy_migration_marker(component_id).touch(exist_ok=True)
    pending = _pending_removal_path(component_id)
    temporary = pending.with_name(pending.name + f'.{uuid.uuid4().hex}.tmp')
    try:
        temporary.write_text('remove on next startup\n', encoding='ascii')
        os.replace(temporary, pending)
    finally:
        temporary.unlink(missing_ok=True)
