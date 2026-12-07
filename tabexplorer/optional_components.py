"""Install and load optional runtime components."""

import hashlib
import importlib
import importlib.machinery
import json
import os
from pathlib import Path, PurePosixPath
import shutil
import subprocess
import sys
import tempfile
import urllib.error
import urllib.request
import uuid
import zipfile


RELEASE_COMPONENT_MANIFEST = (
    'https://github.com/caojinyuan/TabEx/releases/latest/download/TabEx-components.json'
)
RELEASE_COMPONENT_BASE = 'https://github.com/caojinyuan/TabEx/releases/latest/download/'
MAX_COMPONENT_DOWNLOAD = 1024 * 1024 * 1024
MAX_COMPONENT_EXPANDED = 2 * 1024 * 1024 * 1024
MAX_COMPONENT_FILES = 100000

COMPONENTS = {
    'ocr': {
        'name': '离线 OCR',
        'modules': ('rapidocr', 'onnxruntime', 'cv2', 'numpy'),
        'source_packages': ('rapidocr', 'onnxruntime'),
        'requirements': 'requirements-ocr.txt',
        'asset': 'TabEx-component-ocr.zip',
    },
    'documents': {
        'name': 'PDF / Office 文档预览',
        'modules': ('pypdf', 'pypdfium2', 'openpyxl', 'xlrd', 'mammoth'),
        'source_packages': ('pypdf', 'pypdfium2', 'openpyxl', 'xlrd', 'mammoth'),
        'requirements': 'requirements-preview.txt',
        'asset': 'TabEx-component-documents.zip',
    },
}

_DLL_DIRECTORY_HANDLES = []
_ACTIVATED_COMPONENT_PATHS = set()
_COMPONENT_ERRORS = {}


def _component_root():
    override = os.environ.get('TABEX_COMPONENTS_DIR')
    if override:
        return Path(override).expanduser().resolve()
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


def component_installed(component_id):
    directory = _component_directory(component_id)
    if getattr(sys, 'frozen', False):
        if _pending_removal_path(component_id).exists():
            return False
        try:
            metadata = json.loads((directory / 'component.json').read_text(encoding='utf-8'))
        except (OSError, ValueError):
            return False
        if not isinstance(metadata, dict):
            return False
        site_packages = directory / 'site-packages'
        return (metadata.get('id') == component_id and site_packages.is_dir()
                and all(_package_payload_present(site_packages, name)
                        for name in COMPONENTS[component_id]['modules']))
    return _source_component_available(component_id)


def activate_optional_component_paths():
    """Expose installed frozen-build packages and their native DLL directories."""
    if not getattr(sys, 'frozen', False):
        return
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
        else:
            _COMPONENT_ERRORS.pop(component_id, None)
        importlib.invalidate_caches()


def _app_version():
    from TabEx import APP_VERSION
    return APP_VERSION


def _notify(progress, message):
    if progress:
        progress(message)


def _read_manifest(progress):
    from .i18n import tr
    _notify(progress, tr("正在检查可选组件版本…"))
    request = urllib.request.Request(
        RELEASE_COMPONENT_MANIFEST,
        headers={'User-Agent': f'TabEx/{_app_version()}', 'Accept': 'application/json'},
    )
    try:
        with urllib.request.urlopen(request, timeout=30) as response:
            data = response.read(1024 * 1024 + 1)
    except urllib.error.HTTPError as error:
        if error.code == 404:
            raise ValueError(tr("此版本尚未发布可选功能组件。")) from error
        raise
    if len(data) > 1024 * 1024:
        raise ValueError('Optional component manifest is too large.')
    manifest = json.loads(data.decode('utf-8'))
    if not isinstance(manifest, dict) or manifest.get('app_version') != _app_version():
        raise ValueError('No optional components are published for this TabEx version.')
    components = manifest.get('components')
    if not isinstance(components, dict):
        raise ValueError('Optional component manifest is invalid.')
    return components


def _validate_archive_member(info, destination, expanded_size):
    member_path = PurePosixPath(info.filename)
    if (member_path.is_absolute() or not member_path.parts
            or any(part in ('', '.', '..') for part in member_path.parts)
            or '\\' in info.filename or any(':' in part for part in member_path.parts)):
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


def _extract_component(archive_path, destination, component_id):
    destination.mkdir(parents=True, exist_ok=False)
    expanded_size = 0
    with zipfile.ZipFile(archive_path) as archive:
        members = archive.infolist()
        if len(members) > MAX_COMPONENT_FILES:
            raise ValueError('Optional component archive contains too many files.')
        for info in members:
            target, expanded_size = _validate_archive_member(info, destination, expanded_size)
            if info.is_dir():
                target.mkdir(parents=True, exist_ok=True)
                continue
            target.parent.mkdir(parents=True, exist_ok=True)
            with archive.open(info) as source, target.open('wb') as output:
                shutil.copyfileobj(source, output)
    metadata_path = destination / 'component.json'
    metadata = json.loads(metadata_path.read_text(encoding='utf-8'))
    if (not isinstance(metadata, dict) or metadata.get('id') != component_id
            or metadata.get('app_version') != _app_version()
            or not (destination / 'site-packages').is_dir()):
        raise ValueError('Optional component archive metadata is invalid.')
    site_packages = destination / 'site-packages'
    if not all(_package_payload_present(site_packages, name)
               for name in COMPONENTS[component_id]['modules']):
        raise ValueError('Optional component archive is missing required packages.')
    if component_id == 'ocr':
        models = site_packages / 'rapidocr' / 'models'
        if any(not (models / name).is_file() for name in (
                'PP-OCRv6_det_small.onnx', 'PP-OCRv6_rec_small.onnx',
                'ch_ppocr_mobile_v2.0_cls_mobile.onnx')):
            raise ValueError('Optional OCR component is missing required offline models.')


def _install_frozen_component(component_id, progress):
    from .i18n import tr
    manifest = _read_manifest(progress)
    component = manifest.get(component_id)
    expected_asset = COMPONENTS[component_id]['asset']
    if not isinstance(component, dict) or component.get('asset') != expected_asset:
        raise ValueError(f'No compatible {COMPONENTS[component_id]["name"]} component is available.')
    size = component.get('size')
    digest = component.get('sha256')
    if (type(size) is not int or size <= 0 or size > MAX_COMPONENT_DOWNLOAD
            or not isinstance(digest, str) or len(digest) != 64
            or any(character not in '0123456789abcdef' for character in digest.lower())):
        raise ValueError('Optional component manifest has invalid package metadata.')
    request = urllib.request.Request(
        RELEASE_COMPONENT_BASE + expected_asset,
        headers={'User-Agent': f'TabEx/{_app_version()}'},
    )
    root = _component_root()
    root.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=f'.{component_id}-install-', dir=root) as temporary:
        temporary = Path(temporary)
        archive_path = temporary / expected_asset
        component_name = tr(COMPONENTS[component_id]['name'])
        _notify(progress, tr("正在下载 {}…").format(component_name))
        hasher = hashlib.sha256()
        downloaded = 0
        try:
            with urllib.request.urlopen(request, timeout=60) as response, archive_path.open('wb') as output:
                while True:
                    block = response.read(1024 * 1024)
                    if not block:
                        break
                    downloaded += len(block)
                    if downloaded > size or downloaded > MAX_COMPONENT_DOWNLOAD:
                        raise ValueError('Downloaded component exceeds the expected size.')
                    hasher.update(block)
                    output.write(block)
                    _notify(progress, tr("正在下载 {}… {}%").format(component_name, downloaded * 100 // size))
        except urllib.error.HTTPError as error:
            if error.code == 404:
                raise ValueError(tr("此版本缺少 {} 组件安装包。").format(component_name)) from error
            raise
        if downloaded != size or hasher.hexdigest() != digest.lower():
            raise ValueError('Optional component download failed size or SHA-256 verification.')

        staged = temporary / 'staged'
        _notify(progress, tr("正在校验并安装…"))
        _extract_component(archive_path, staged, component_id)
        destination = _component_directory(component_id)
        backup = temporary / 'previous'
        if destination.exists():
            os.replace(destination, backup)
        try:
            os.replace(staged, destination)
        except OSError:
            if backup.exists():
                os.replace(backup, destination)
            raise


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
    pending = _pending_removal_path(component_id)
    temporary = pending.with_name(pending.name + f'.{uuid.uuid4().hex}.tmp')
    try:
        temporary.write_text('remove on next startup\n', encoding='ascii')
        os.replace(temporary, pending)
    finally:
        temporary.unlink(missing_ok=True)
