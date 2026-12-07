"""Optional runtime component packaging, validation and installation."""

import hashlib
import io
import json
import os
from pathlib import Path
import sys
import tempfile
import unittest
import zipfile
from unittest.mock import Mock, patch


def _component_archive(component_id, version='4.34'):
    output = io.BytesIO()
    modules = {
        'ocr': ('rapidocr', 'onnxruntime', 'cv2', 'numpy'),
        'documents': ('pypdf', 'pypdfium2', 'openpyxl', 'xlrd', 'mammoth'),
    }[component_id]
    with zipfile.ZipFile(output, 'w') as archive:
        archive.writestr('component.json', json.dumps({'id': component_id, 'app_version': version}))
        for module in modules:
            archive.writestr(f'site-packages/{module}/__init__.py', '')
        if component_id == 'ocr':
            for name in ('PP-OCRv6_det_small.onnx', 'PP-OCRv6_rec_small.onnx',
                         'ch_ppocr_mobile_v2.0_cls_mobile.onnx'):
                archive.writestr(f'site-packages/rapidocr/models/{name}', b'model')
    return output.getvalue()


def _wheel(component_id):
    output = io.BytesIO()
    from tabexplorer.optional_components import COMPONENTS
    with zipfile.ZipFile(output, 'w') as archive:
        for module in COMPONENTS[component_id]['modules']:
            archive.writestr(f'{module}/__init__.py', '')
        if component_id == 'ocr':
            for name in ('PP-OCRv6_det_small.onnx', 'PP-OCRv6_rec_small.onnx',
                         'ch_ppocr_mobile_v2.0_cls_mobile.onnx'):
                archive.writestr(f'rapidocr/models/{name}', b'model')
        archive.writestr('example-1.data/purelib/extra.py', 'extra')
        archive.writestr('example-1.data/scripts/example.py', 'not installed')
    return output.getvalue()


def _wheel_lock(payload):
    name = 'example-1-py3-none-any.whl'
    return [(name, 'https://files.pythonhosted.org/packages/' + name,
             len(payload), hashlib.sha256(payload).hexdigest())]


class OptionalComponentPackagingTests(unittest.TestCase):
    def test_frozen_components_default_to_executable_directory_and_respect_override(self):
        from tabexplorer import optional_components as components

        with tempfile.TemporaryDirectory() as temporary, \
                patch.object(sys, 'frozen', True, create=True), \
                patch.object(sys, 'executable', str(Path(temporary) / 'app' / 'TabEx.exe')), \
                patch.dict(os.environ, {'TABEX_COMPONENTS_DIR': ''}):
            self.assertEqual(components._component_root(), Path(temporary) / 'app' / 'TabEx_components')
            override = Path(temporary) / 'isolated'
            with patch.dict(os.environ, {'TABEX_COMPONENTS_DIR': str(override)}):
                self.assertEqual(components._component_root(), override)

    def test_frozen_install_writes_next_to_executable(self):
        from tabexplorer import optional_components as components

        wheel = _wheel('documents')
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            executable = root / 'app' / 'TabEx.exe'
            executable.parent.mkdir()
            with patch.object(sys, 'frozen', True, create=True), \
                    patch.object(sys, 'executable', str(executable)), \
                    patch.object(components, '_app_version', return_value='4.36'), \
                    patch.object(components, 'LOCKED_WHEELS', {'documents': _wheel_lock(wheel)}), \
                    patch.object(components, '_open_wheel', return_value=io.BytesIO(wheel)), \
                    patch.dict(os.environ, {'LOCALAPPDATA': str(root / 'local'), 'TABEX_COMPONENTS_DIR': ''}):
                components.install_component('documents')
                self.assertTrue(components.component_installed('documents'))
                self.assertTrue((executable.parent / 'TabEx_components' / 'documents' / 'component.json').is_file())
                self.assertFalse((root / 'local' / 'TabEx' / 'components' / 'documents').exists())

    def test_legacy_components_copy_once_and_uninstall_does_not_restore_them(self):
        from tabexplorer import optional_components as components

        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            legacy = root / 'local' / 'TabEx' / 'components' / 'ocr'
            with zipfile.ZipFile(io.BytesIO(_component_archive('ocr'))) as archive:
                archive.extractall(legacy)
            executable = root / 'app' / 'TabEx.exe'
            executable.parent.mkdir()
            with patch.object(sys, 'frozen', True, create=True), \
                    patch.object(sys, 'executable', str(executable)), \
                    patch.object(sys, 'path', list(sys.path)), \
                    patch.object(components, '_ACTIVATED_COMPONENT_PATHS', set()), \
                    patch.object(components, '_DLL_DIRECTORY_HANDLES', []), \
                    patch.object(components, '_COMPONENT_ERRORS', {}), \
                    patch.dict(os.environ, {'LOCALAPPDATA': str(root / 'local'), 'TABEX_COMPONENTS_DIR': ''}):
                components.activate_optional_component_paths()
                installed = executable.parent / 'TabEx_components' / 'ocr'
                self.assertTrue(components.component_installed('ocr'))
                self.assertTrue(legacy.is_dir())
                self.assertTrue((installed / 'site-packages' / 'rapidocr' / 'models'
                                 / 'PP-OCRv6_det_small.onnx').is_file())
                components.remove_component('ocr')
                components.activate_optional_component_paths()
                self.assertFalse(installed.exists())
                self.assertFalse(components.component_installed('ocr'))
                self.assertTrue(legacy.is_dir())
                components.activate_optional_component_paths()
                self.assertFalse(installed.exists())

    def test_portable_component_takes_priority_and_removal_marker_prevents_resurrection(self):
        from tabexplorer import optional_components as components

        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            app = root / 'app'
            portable = app / 'components'
            shared = root / 'local' / 'TabEx' / 'components'
            for directory in (portable / 'ocr', shared / 'ocr'):
                with zipfile.ZipFile(io.BytesIO(_component_archive('ocr'))) as archive:
                    archive.extractall(directory)
            (portable / 'ocr' / 'source.txt').write_text('portable', encoding='utf-8')
            (shared / 'ocr' / 'source.txt').write_text('shared', encoding='utf-8')
            with patch.object(sys, 'frozen', True, create=True), \
                    patch.object(sys, 'executable', str(app / 'TabEx.exe')), \
                    patch.dict(os.environ, {'LOCALAPPDATA': str(root / 'local'), 'TABEX_COMPONENTS_DIR': ''}):
                components._migrate_legacy_component('ocr')
                current = app / 'TabEx_components' / 'ocr'
                self.assertEqual((current / 'source.txt').read_text(encoding='utf-8'), 'portable')
                self.assertTrue((portable / 'ocr').exists())

            other = root / 'another'
            (other / 'components').mkdir(parents=True)
            (other / 'components' / '.ocr.remove').touch()
            with patch.object(sys, 'frozen', True, create=True), \
                    patch.object(sys, 'executable', str(other / 'TabEx.exe')), \
                    patch.dict(os.environ, {'LOCALAPPDATA': str(root / 'local'), 'TABEX_COMPONENTS_DIR': ''}):
                components._migrate_legacy_component('ocr')
                (other / 'components' / '.ocr.remove').unlink()
                components._migrate_legacy_component('ocr')
                self.assertFalse((other / 'TabEx_components' / 'ocr').exists())
                self.assertTrue((other / 'TabEx_components' / '.ocr.legacy-migrated').exists())

    def test_portable_uninstall_tombstone_prevents_older_user_component_restoration(self):
        from tabexplorer import optional_components as components

        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            app = root / 'app'
            portable = app / 'components'
            portable.mkdir(parents=True)
            (portable / '.ocr.legacy-migrated').touch()
            with zipfile.ZipFile(io.BytesIO(_component_archive('ocr'))) as archive:
                archive.extractall(root / 'local' / 'TabEx' / 'components' / 'ocr')
            with patch.object(sys, 'frozen', True, create=True), \
                    patch.object(sys, 'executable', str(app / 'TabEx.exe')), \
                    patch.dict(os.environ, {'LOCALAPPDATA': str(root / 'local'), 'TABEX_COMPONENTS_DIR': ''}):
                components._migrate_legacy_component('ocr')
                self.assertFalse((app / 'TabEx_components' / 'ocr').exists())
                self.assertTrue((app / 'TabEx_components' / '.ocr.legacy-migrated').exists())

    def test_legacy_migration_failure_is_reported_and_can_retry(self):
        from tabexplorer import optional_components as components

        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            legacy = root / 'local' / 'TabEx' / 'components' / 'documents'
            with zipfile.ZipFile(io.BytesIO(_component_archive('documents'))) as archive:
                archive.extractall(legacy)
            executable = root / 'app' / 'TabEx.exe'
            executable.parent.mkdir()
            with patch.object(sys, 'frozen', True, create=True), \
                    patch.object(sys, 'executable', str(executable)), \
                    patch.object(sys, 'path', list(sys.path)), \
                    patch.object(components, '_ACTIVATED_COMPONENT_PATHS', set()), \
                    patch.object(components, '_DLL_DIRECTORY_HANDLES', []), \
                    patch.object(components, '_COMPONENT_ERRORS', {}), \
                    patch.dict(os.environ, {'LOCALAPPDATA': str(root / 'local'), 'TABEX_COMPONENTS_DIR': ''}):
                with patch.object(components.shutil, 'copytree', side_effect=PermissionError('access denied')):
                    components.activate_optional_component_paths()
                self.assertIn('access denied', components.component_error('documents'))
                self.assertFalse(components.component_installed('documents'))
                self.assertTrue(legacy.is_dir())
                components.activate_optional_component_paths()
                self.assertTrue(components.component_installed('documents'))
                self.assertEqual(components.component_error('documents'), '')

    def test_migration_retries_transient_windows_rename_lock(self):
        from tabexplorer import optional_components as components

        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            legacy = root / 'app' / 'components' / 'documents'
            with zipfile.ZipFile(io.BytesIO(_component_archive('documents'))) as archive:
                archive.extractall(legacy)
            locked = PermissionError('file in use')
            locked.winerror = 5
            rename = os.rename
            attempts = []

            def rename_once(source, destination):
                attempts.append(source)
                if len(attempts) == 1:
                    raise locked
                rename(source, destination)

            with patch.object(sys, 'frozen', True, create=True), \
                    patch.object(sys, 'executable', str(root / 'app' / 'TabEx.exe')), \
                    patch.dict(os.environ, {'LOCALAPPDATA': str(root / 'local'), 'TABEX_COMPONENTS_DIR': ''}), \
                    patch.object(components.os, 'rename', side_effect=rename_once), \
                    patch.object(components.time, 'sleep'):
                components._migrate_legacy_component('documents')
                self.assertEqual(len(attempts), 2)
                self.assertTrue(components.component_installed('documents'))
                self.assertTrue(legacy.is_dir())

    def test_legacy_pending_removal_and_override_do_not_trigger_migration(self):
        from tabexplorer import optional_components as components

        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            legacy_root = root / 'local' / 'TabEx' / 'components'
            legacy = legacy_root / 'ocr'
            with zipfile.ZipFile(io.BytesIO(_component_archive('ocr'))) as archive:
                archive.extractall(legacy)
            (legacy_root / '.ocr.remove').touch()
            executable = root / 'app' / 'TabEx.exe'
            executable.parent.mkdir()
            with patch.object(sys, 'frozen', True, create=True), \
                    patch.object(sys, 'executable', str(executable)), \
                    patch.dict(os.environ, {'LOCALAPPDATA': str(root / 'local'), 'TABEX_COMPONENTS_DIR': ''}):
                components.activate_optional_component_paths()
                self.assertFalse((executable.parent / 'TabEx_components' / 'ocr').exists())
                (legacy_root / '.ocr.remove').unlink()
                with patch.dict(os.environ, {'TABEX_COMPONENTS_DIR': str(root / 'override')}):
                    components.activate_optional_component_paths()
                self.assertFalse((root / 'override' / 'ocr').exists())
                self.assertTrue(legacy.exists())

    def test_wheel_lock_covers_all_pinned_requirements(self):
        from tabexplorer.optional_wheels import LOCKED_WHEELS

        root = Path(__file__).resolve().parents[1] / 'requirements'
        for component, filename in (('ocr', 'requirements-ocr.txt'), ('documents', 'requirements-preview.txt')):
            locked = {name.split('-', 2)[0].replace('_', '-').lower(): name.split('-', 2)[1]
                      for name, _url, _size, _digest in LOCKED_WHEELS[component]}
            for requirement in (root / filename).read_text(encoding='utf-8').splitlines():
                requirement = requirement.split('#', 1)[0].strip()
                if requirement:
                    name, version = requirement.split('==')
                    self.assertEqual(locked.get(name.replace('_', '-').lower()), version, requirement)

    def test_build_retries_temporary_windows_sharing_violation(self):
        from tools import build_release

        with tempfile.TemporaryDirectory() as temporary:
            payload = Path(temporary) / 'payload'
            payload.mkdir()
            (payload / 'file').write_text('test', encoding='utf-8')
            locked = PermissionError('file in use')
            locked.winerror = 32
            remove = build_release.os.rmdir
            calls = []

            def remove_once(path, *args, **kwargs):
                calls.append(path)
                if Path(path) == payload and calls.count(path) == 1:
                    raise locked
                remove(path, *args, **kwargs)

            with patch.object(build_release.os, 'rmdir', side_effect=remove_once), \
                    patch.object(build_release.time, 'sleep') as sleep:
                build_release._remove_component_payload(payload)
            self.assertFalse(payload.exists())
            self.assertEqual(sum(Path(path) == payload for path in calls), 2)
            sleep.assert_called_once_with(0.25)

    def test_build_does_not_hide_unrelated_cleanup_errors(self):
        from tools import build_release

        with tempfile.TemporaryDirectory() as temporary:
            payload = Path(temporary) / 'payload'
            payload.mkdir()
            with patch.object(build_release.os, 'rmdir', side_effect=PermissionError('access denied')), \
                    patch.object(build_release.time, 'sleep') as sleep:
                with self.assertRaisesRegex(PermissionError, 'access denied'):
                    build_release._remove_component_payload(payload)
            sleep.assert_not_called()

    def test_build_reports_persistent_sharing_violation(self):
        from tools import build_release

        locked = PermissionError('file still in use')
        locked.winerror = 32
        with tempfile.TemporaryDirectory() as temporary:
            payload = Path(temporary) / 'payload'
            payload.mkdir()
            with patch.object(build_release.os, 'rmdir', side_effect=locked) as rmdir, \
                    patch.object(build_release.time, 'sleep') as sleep:
                with self.assertRaisesRegex(PermissionError, 'file still in use'):
                    build_release._remove_component_payload(payload)
            self.assertEqual(rmdir.call_count, 10)
            self.assertEqual(sleep.call_count, 9)

    def test_source_uninstall_uses_current_python_and_keeps_shared_dependencies(self):
        from tabexplorer import optional_components as components

        with patch.object(sys, 'frozen', False, create=True), \
                patch.object(components.subprocess, 'run', return_value=Mock(returncode=0)) as run, \
                patch.object(components.importlib.machinery.PathFinder, 'find_spec', return_value=None):
            components.remove_component('ocr')
        command = run.call_args.args[0]
        self.assertEqual(command[1:6], ['-m', 'pip', '--isolated', 'uninstall', '-y'])
        self.assertEqual(command[6:], ['rapidocr', 'onnxruntime'])
        self.assertNotIn('numpy', command)
        self.assertNotIn('opencv-python-headless', command)

    def test_source_uninstall_surfaces_pip_failures_and_remaining_packages(self):
        from tabexplorer import optional_components as components

        with patch.object(sys, 'frozen', False, create=True), \
                patch.object(components.subprocess, 'run', return_value=Mock(
                    returncode=1, stderr='locked file', stdout='')):
            with self.assertRaisesRegex(RuntimeError, 'locked file'):
                components.remove_component('documents')
        with patch.object(sys, 'frozen', False, create=True), \
                patch.object(components.subprocess, 'run', return_value=Mock(returncode=0)), \
                patch.object(components.importlib.machinery.PathFinder, 'find_spec', return_value=object()):
            with self.assertRaisesRegex(RuntimeError, '卸载后仍检测到组件'):
                components.remove_component('documents')

    def test_build_writes_versioned_archives_and_sha256_manifest(self):
        from tools.build_release import build_optional_components

        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            (root / 'TabEx.py').write_text('APP_VERSION = "4.34"\n', encoding='utf-8')
            requirements = root / 'requirements'
            requirements.mkdir()
            (requirements / 'requirements-ocr.txt').write_text('ocr\n', encoding='utf-8')
            (requirements / 'requirements-preview.txt').write_text('documents\n', encoding='utf-8')

            def install_target(command, **_kwargs):
                target = Path(command[command.index('--target') + 1])
                component_id = 'ocr' if 'requirements-ocr.txt' in command[-1] else 'documents'
                payload = _component_archive(component_id)
                with zipfile.ZipFile(io.BytesIO(payload)) as package:
                    for name in package.namelist():
                        if name.startswith('site-packages/'):
                            destination = target / Path(name).relative_to('site-packages')
                            destination.parent.mkdir(parents=True, exist_ok=True)
                            destination.write_bytes(package.read(name))
                manual = target / 'share' / 'man' / 'man1' / 'isympy.1'
                manual.parent.mkdir(parents=True)
                manual.write_text('manual', encoding='utf-8')

            output = root / 'staging'
            manifest_path = build_optional_components(root, output, run=install_target)
            manifest = json.loads(manifest_path.read_text(encoding='utf-8'))
            self.assertEqual(manifest['app_version'], '4.34')
            self.assertEqual(set(manifest['components']), {'ocr', 'documents'})
            for component in manifest['components'].values():
                archive = output / component['asset']
                self.assertEqual(archive.stat().st_size, component['size'])
                self.assertEqual(hashlib.sha256(archive.read_bytes()).hexdigest(), component['sha256'])
                with zipfile.ZipFile(archive) as package:
                    self.assertIn('component.json', package.namelist())
                    self.assertTrue(any(name.startswith('site-packages/') for name in package.namelist()))

    def test_build_creates_missing_component_output_directory(self):
        from tools import build_release

        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            (root / 'tools').mkdir()
            for name in ('es.exe', 'rg.exe'):
                (root / 'tools' / name).touch()

            def run(command, **_kwargs):
                if 'PyInstaller' in command:
                    dist = Path(command[command.index('--distpath') + 1])
                    dist.mkdir()
                    (dist / 'TabEx.exe').write_bytes(b'executable')

            def build_components(_root, destination, run=None):
                destination.mkdir()
                (destination / 'TabEx-components.json').write_text('{}', encoding='utf-8')

            with patch.object(build_release, 'collect_msvc_runtime', return_value=[]), \
                    patch.object(build_release, 'build_optional_components', side_effect=build_components):
                build_release.build(root, install=False, run=run, onefile=True,
                                    include_components=True,
                                    verify=lambda *_args, **_kwargs: {'ok': True, 'frozen': True})

            self.assertTrue((root / 'artifacts' / 'optional-components' / 'TabEx-components.json').is_file())

    def test_default_build_does_not_generate_component_archives(self):
        from tools import build_release

        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            (root / 'tools').mkdir()
            for name in ('es.exe', 'rg.exe'):
                (root / 'tools' / name).touch()

            def run(command, **_kwargs):
                if 'PyInstaller' in command:
                    dist = Path(command[command.index('--distpath') + 1])
                    dist.mkdir()
                    (dist / 'TabEx.exe').write_bytes(b'executable')

            with patch.object(build_release, 'collect_msvc_runtime', return_value=[]), \
                    patch.object(build_release, 'build_optional_components') as build_components:
                build_release.build(root, install=False, run=run, onefile=True,
                                    verify=lambda *_args, **_kwargs: {'ok': True, 'frozen': True})
            build_components.assert_not_called()

    def test_component_install_downloads_hash_checks_and_atomically_installs(self):
        from tabexplorer import optional_components as components

        wheel = _wheel('ocr')
        with tempfile.TemporaryDirectory() as temporary, patch.dict(
                os.environ, TABEX_COMPONENTS_DIR=temporary), patch.object(sys, 'frozen', True, create=True), \
                patch.object(components, '_app_version', return_value='4.34'), \
                patch.object(components, 'LOCKED_WHEELS', {'ocr': _wheel_lock(wheel)}), \
                patch.object(components, '_open_wheel', return_value=io.BytesIO(wheel)):
            components.install_component('ocr')
            self.assertTrue(components.component_installed('ocr'))
            self.assertEqual(
                (Path(temporary) / 'ocr' / 'site-packages' / 'rapidocr' / 'models'
                 / 'PP-OCRv6_det_small.onnx').read_bytes(),
                b'model',
            )
            site = Path(temporary) / 'ocr' / 'site-packages'
            self.assertTrue((site / 'extra.py').is_file())
            self.assertFalse((site / 'example.py').exists())

    def test_component_download_hash_mismatch_does_not_install_partial_files(self):
        from tabexplorer import optional_components as components

        wheel = _wheel('ocr')
        lock = _wheel_lock(wheel)
        lock[0] = (*lock[0][:3], '0' * 64)
        with tempfile.TemporaryDirectory() as temporary, patch.dict(
                os.environ, TABEX_COMPONENTS_DIR=temporary), patch.object(sys, 'frozen', True, create=True), \
                patch.object(components, '_app_version', return_value='4.34'), \
                patch.object(components, 'LOCKED_WHEELS', {'ocr': lock}), \
                patch.object(components, '_open_wheel', return_value=io.BytesIO(wheel)):
            with self.assertRaisesRegex(ValueError, 'SHA-256'):
                components.install_component('ocr')
            self.assertFalse(components.component_installed('ocr'))
            self.assertEqual(list(Path(temporary).iterdir()), [])

    def test_network_failure_reports_the_wheel(self):
        from tabexplorer import optional_components as components

        wheel = _wheel('ocr')
        with tempfile.TemporaryDirectory() as temporary, patch.dict(
                os.environ, TABEX_COMPONENTS_DIR=temporary), patch.object(sys, 'frozen', True, create=True), \
                patch.object(components, '_app_version', return_value='4.34'), \
                patch.object(components, 'LOCKED_WHEELS', {'ocr': _wheel_lock(wheel)}), \
                patch.object(components, '_open_wheel',
                             side_effect=components.urllib.error.URLError('offline')):
            with self.assertRaisesRegex(RuntimeError, 'example-1.*offline'):
                components.install_component('ocr')

    def test_archive_path_traversal_is_rejected(self):
        from tabexplorer import optional_components as components

        with tempfile.TemporaryDirectory() as temporary:
            archive_path = Path(temporary) / 'unsafe.zip'
            with zipfile.ZipFile(archive_path, 'w') as archive:
                archive.writestr('../escaped.txt', 'bad')
            with self.assertRaisesRegex(ValueError, 'unsafe path'):
                components._extract_wheel(archive_path, Path(temporary) / 'staged',
                                          {'files': 0, 'expanded': 0})
            self.assertFalse((Path(temporary) / 'escaped.txt').exists())

    def test_wheel_rejects_symlink_and_duplicate_files(self):
        from tabexplorer import optional_components as components

        with tempfile.TemporaryDirectory() as temporary:
            path = Path(temporary) / 'wheel.zip'
            symlink = zipfile.ZipInfo('link')
            symlink.external_attr = 0o120777 << 16
            with zipfile.ZipFile(path, 'w') as archive:
                archive.writestr(symlink, 'target')
            with self.assertRaisesRegex(ValueError, 'symbolic link'):
                components._extract_wheel(path, Path(temporary) / 'site', {'files': 0, 'expanded': 0})

            with zipfile.ZipFile(path, 'w') as archive:
                archive.writestr('file.py', 'one')
            site = Path(temporary) / 'site'
            components._extract_wheel(path, site, {'files': 0, 'expanded': 0})
            with self.assertRaises(FileExistsError):
                components._extract_wheel(path, site, {'files': 0, 'expanded': 0})

    def test_incompatible_runtime_does_not_download(self):
        from tabexplorer import optional_components as components

        with patch.object(components.platform, 'machine', return_value='ARM64'), \
                patch.object(components, '_open_wheel') as download:
            with self.assertRaisesRegex(RuntimeError, 'Windows x64'):
                components._install_frozen_component('ocr', None)
            download.assert_not_called()

    def test_replacement_failure_restores_old_component(self):
        from tabexplorer import optional_components as components

        wheel = _wheel('documents')
        replace = os.replace
        with tempfile.TemporaryDirectory() as temporary, patch.dict(
                os.environ, TABEX_COMPONENTS_DIR=temporary), patch.object(sys, 'frozen', True, create=True), \
                patch.object(components, '_app_version', return_value='4.34'), \
                patch.object(components, 'LOCKED_WHEELS', {'documents': _wheel_lock(wheel)}), \
                patch.object(components, '_open_wheel', return_value=io.BytesIO(wheel)):
            destination = Path(temporary) / 'documents'
            destination.mkdir()
            (destination / 'old.txt').write_text('old', encoding='utf-8')

            def failing_replace(source, target):
                if Path(source).name == 'staged':
                    raise OSError('locked')
                return replace(source, target)

            with patch.object(components.os, 'replace', side_effect=failing_replace):
                with self.assertRaisesRegex(OSError, 'locked'):
                    components.install_component('documents')
            self.assertEqual((destination / 'old.txt').read_text(encoding='utf-8'), 'old')

    def test_uninstall_is_deferred_until_next_startup(self):
        from tabexplorer import optional_components as components

        with tempfile.TemporaryDirectory() as temporary, patch.dict(
                os.environ, TABEX_COMPONENTS_DIR=temporary), patch.object(sys, 'frozen', True, create=True), \
                patch.object(components, '_ACTIVATED_COMPONENT_PATHS', set()), \
                patch.object(components, '_DLL_DIRECTORY_HANDLES', []):
            root = Path(temporary) / 'ocr'
            (root / 'site-packages').mkdir(parents=True)
            (root / 'component.json').write_text(json.dumps({'id': 'ocr', 'app_version': '4.34'}),
                                                 encoding='utf-8')
            for module in components.COMPONENTS['ocr']['modules']:
                (root / 'site-packages' / module).mkdir()
            self.assertTrue(components.component_installed('ocr'))
            components.remove_component('ocr')
            self.assertTrue(components.component_removal_pending('ocr'))
            self.assertTrue(root.exists())
            components.activate_optional_component_paths()
            self.assertFalse(root.exists())
            self.assertFalse(components.component_removal_pending('ocr'))


if __name__ == '__main__':
    unittest.main()
