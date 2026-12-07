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


class OptionalComponentPackagingTests(unittest.TestCase):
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
                    (dist / 'TabExplorer.exe').write_bytes(b'executable')

            def build_components(_root, destination, run=None):
                destination.mkdir()
                (destination / 'TabEx-components.json').write_text('{}', encoding='utf-8')

            with patch.object(build_release, 'collect_msvc_runtime', return_value=[]), \
                    patch.object(build_release, 'build_optional_components', side_effect=build_components):
                build_release.build(root, install=False, run=run, onefile=True,
                                    verify=lambda *_args, **_kwargs: {'ok': True, 'frozen': True})

            self.assertTrue((root / 'artifacts' / 'optional-components' / 'TabEx-components.json').is_file())

    def test_component_install_downloads_hash_checks_and_atomically_installs(self):
        from tabexplorer import optional_components as components

        with tempfile.TemporaryDirectory() as temporary, patch.dict(
                os.environ, TABEX_COMPONENTS_DIR=temporary), patch.object(sys, 'frozen', True, create=True), \
                patch.object(components, '_app_version', return_value='4.34'):
            archive = _component_archive('ocr')
            manifest = json.dumps({
                'app_version': '4.34',
                'components': {
                    'ocr': {
                        'asset': 'TabEx-component-ocr.zip',
                        'size': len(archive),
                        'sha256': hashlib.sha256(archive).hexdigest(),
                    },
                },
            }).encode('utf-8')
            with patch.object(components.urllib.request, 'urlopen',
                              side_effect=[io.BytesIO(manifest), io.BytesIO(archive)]):
                components.install_component('ocr')
            self.assertTrue(components.component_installed('ocr'))
            self.assertEqual(
                (Path(temporary) / 'ocr' / 'site-packages' / 'rapidocr' / 'models'
                 / 'PP-OCRv6_det_small.onnx').read_bytes(),
                b'model',
            )

    def test_component_download_hash_mismatch_does_not_install_partial_files(self):
        from tabexplorer import optional_components as components

        with tempfile.TemporaryDirectory() as temporary, patch.dict(
                os.environ, TABEX_COMPONENTS_DIR=temporary), patch.object(sys, 'frozen', True, create=True), \
                patch.object(components, '_app_version', return_value='4.34'):
            archive = _component_archive('ocr')
            manifest = json.dumps({
                'app_version': '4.34',
                'components': {
                    'ocr': {
                        'asset': 'TabEx-component-ocr.zip',
                        'size': len(archive),
                        'sha256': '0' * 64,
                    },
                },
            }).encode('utf-8')
            with patch.object(components.urllib.request, 'urlopen',
                              side_effect=[io.BytesIO(manifest), io.BytesIO(archive)]):
                with self.assertRaisesRegex(ValueError, 'SHA-256'):
                    components.install_component('ocr')
            self.assertFalse(components.component_installed('ocr'))
            self.assertEqual(list(Path(temporary).iterdir()), [])

    def test_missing_release_assets_have_actionable_errors(self):
        from tabexplorer import optional_components as components

        missing_manifest = components.urllib.error.HTTPError(
            components.RELEASE_COMPONENT_MANIFEST, 404, 'Not Found', {}, None)
        with patch.object(components.urllib.request, 'urlopen', side_effect=missing_manifest):
            with self.assertRaisesRegex(ValueError, '尚未发布'):
                components._read_manifest(None)

        with tempfile.TemporaryDirectory() as temporary, patch.dict(
                os.environ, TABEX_COMPONENTS_DIR=temporary), patch.object(sys, 'frozen', True, create=True), \
                patch.object(components, '_app_version', return_value='4.34'), \
                patch.object(components, '_read_manifest', return_value={
                    'ocr': {'asset': 'TabEx-component-ocr.zip', 'size': 1, 'sha256': '0' * 64},
                }):
            missing_archive = components.urllib.error.HTTPError(
                components.RELEASE_COMPONENT_BASE + 'TabEx-component-ocr.zip',
                404, 'Not Found', {}, None)
            with patch.object(components.urllib.request, 'urlopen', side_effect=missing_archive):
                with self.assertRaisesRegex(ValueError, '缺少'):
                    components.install_component('ocr')

    def test_archive_path_traversal_is_rejected(self):
        from tabexplorer import optional_components as components

        with tempfile.TemporaryDirectory() as temporary, patch.object(
                components, '_app_version', return_value='4.34'):
            archive_path = Path(temporary) / 'unsafe.zip'
            with zipfile.ZipFile(archive_path, 'w') as archive:
                archive.writestr('../escaped.txt', 'bad')
            with self.assertRaisesRegex(ValueError, 'unsafe path'):
                components._extract_component(archive_path, Path(temporary) / 'staged', 'ocr')
            self.assertFalse((Path(temporary) / 'escaped.txt').exists())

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
