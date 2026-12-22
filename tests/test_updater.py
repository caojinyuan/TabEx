"""应用内更新与发布签名：Ed25519 向量、清单校验、下载校验、解压防穿越、替换与回滚。

不访问网络：urlopen 用内存数据代替；替换在临时目录中模拟安装目录。
"""

import hashlib
import io
import json
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
import zipfile

from tabexplorer import signing, updater

SEED = bytes.fromhex('9d61b19deffd5a60ba844af492ec2cc44449c5697b326919703bac031cae7f60')
PUBLIC = signing.public_key(SEED).hex()


class SigningTests(unittest.TestCase):
    def test_rfc8032_vectors(self):
        self.assertEqual(PUBLIC, 'd75a980182b10ab7d54bfed3c964073a0ee172f3daa62325af021a68f707511a')
        seed2 = bytes.fromhex('4ccd089b28ff96da9db6c346ec114e0f5b8a319f35aba624da8cf6ed4fb8a6fb')
        signature = signing.sign(seed2, b'\x72')
        self.assertEqual(signature.hex(), '92a009a9f0d4cab8720e820b5f642540a2b27b5416503f8fb3762223ebdb69da'
                                          '085ac1e43e15996e458f3613d0f11d8c387b2eaeb4302aeeb00d291612bb0c00')
        self.assertTrue(signing.verify(signing.public_key(seed2), b'\x72', signature))
        self.assertFalse(signing.verify(signing.public_key(seed2), b'\x73', signature))
        tampered = bytearray(signature)
        tampered[5] ^= 1
        self.assertFalse(signing.verify(signing.public_key(seed2), b'\x72', bytes(tampered)))

    def test_embedded_public_key_is_valid_point(self):
        for key in signing.RELEASE_PUBLIC_KEYS:
            self.assertEqual(len(bytes.fromhex(key)), 32)
            self.assertIsNotNone(signing._decompress(bytes.fromhex(key)))

    def manifest(self, **overrides):
        data = signing.build_manifest('9.99', 'v9.99', 1234, 'ab' * 32, notes='hello')
        if overrides:
            parsed = json.loads(data)
            parsed.update(overrides)
            data = json.dumps(parsed).encode('utf-8')
        return data

    def test_manifest_verification(self):
        data = self.manifest()
        signature = signing.encode_signature(signing.sign(SEED, data))
        parsed = signing.verify_manifest(data, signature, [PUBLIC])
        self.assertEqual((parsed['version'], parsed['package']['size']), ('9.99', 1234))
        with self.assertRaises(signing.ManifestError):
            signing.verify_manifest(data + b' ', signature, [PUBLIC])
        with self.assertRaises(signing.ManifestError):
            signing.verify_manifest(data, signature, [signing.public_key(os.urandom(32)).hex()])
        with self.assertRaises(signing.ManifestError):
            signing.verify_manifest(data, 'not base64!!', [PUBLIC])
        bad = self.manifest(app='Other')
        with self.assertRaises(signing.ManifestError):
            signing.verify_manifest(bad, signing.encode_signature(signing.sign(SEED, bad)), [PUBLIC])


def make_package(directory, version='9.99'):
    package = Path(directory) / 'TabEx.zip'
    with zipfile.ZipFile(package, 'w') as archive:
        archive.writestr('TabEx/TabEx.exe', b'MZ-new-' + version.encode())
        archive.writestr('TabEx/TabEx_internal/lib.dat', b'new-lib')
    return package


class FakeResponse(io.BytesIO):
    def __enter__(self):
        return self

    def __exit__(self, *args):
        self.close()


class DownloadTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def release(self, package):
        data = package.read_bytes()
        manifest = signing.build_manifest('9.99', 'v9.99', len(data), hashlib.sha256(data).hexdigest())
        signature = signing.encode_signature(signing.sign(SEED, manifest)).encode('ascii')
        prefix = updater.DOWNLOAD_PREFIX + 'v9.99/'
        blobs = {prefix + signing.MANIFEST_ASSET: manifest, prefix + signing.SIGNATURE_ASSET: signature,
                 prefix + signing.PACKAGE_ASSET: data}
        release = {'tag_name': 'v9.99', 'assets': [
            {'name': name, 'browser_download_url': prefix + name}
            for name in (signing.MANIFEST_ASSET, signing.SIGNATURE_ASSET, signing.PACKAGE_ASSET)]}
        release['assets'].append({'name': 'evil.json', 'browser_download_url': 'https://evil.example/x'})
        return release, blobs

    def opener(self, blobs):
        def open_url(url, timeout=20, headers=None):
            return FakeResponse(blobs[url])
        return open_url

    def test_fetch_verify_download_extract(self):
        (self.root / 'pkg-src').mkdir()
        package = make_package(self.root / 'pkg-src')
        release, blobs = self.release(package)
        self.assertNotIn('evil.json', updater.release_assets(release))
        with patch.object(updater, '_open', side_effect=self.opener(blobs)):
            manifest = updater.fetch_signed_manifest(release, public_keys=[PUBLIC])
            self.assertEqual(manifest['version'], '9.99')
            progress = []
            staged = updater.prepare_update(manifest, progress=lambda done, total: progress.append(done),
                                            base=str(self.root / 'install'))
        self.assertTrue(os.path.isfile(os.path.join(staged, 'TabEx.exe')))
        self.assertEqual(progress[-1], manifest['package']['size'])
        with patch.object(updater, '_open', side_effect=self.opener(blobs)):
            with self.assertRaises(updater.UpdateError):
                updater.fetch_signed_manifest(release, public_keys=[signing.public_key(os.urandom(32)).hex()])

    def test_tampered_package_is_rejected(self):
        (self.root / 'p').mkdir()
        package = make_package(self.root / 'p')
        release, blobs = self.release(package)
        package_url = updater.DOWNLOAD_PREFIX + 'v9.99/' + signing.PACKAGE_ASSET
        blobs[package_url] = blobs[package_url][:-1] + b'X'
        with patch.object(updater, '_open', side_effect=self.opener(blobs)):
            manifest = updater.fetch_signed_manifest(release, public_keys=[PUBLIC])
            with self.assertRaises(updater.UpdateError):
                updater.prepare_update(manifest, base=str(self.root / 'install'))
        leftovers = list((self.root / 'install').rglob('*.part'))
        self.assertEqual(leftovers, [])

    def test_release_without_manifest_returns_none(self):
        self.assertIsNone(updater.fetch_signed_manifest({'assets': []}, public_keys=[PUBLIC]))

    def test_extract_rejects_path_traversal(self):
        bad = self.root / 'bad.zip'
        with zipfile.ZipFile(bad, 'w') as archive:
            archive.writestr('TabEx/../../evil.txt', b'x')
        with self.assertRaises(updater.UpdateError):
            updater.extract_package(bad, str(self.root / 'out'))
        missing = self.root / 'missing.zip'
        with zipfile.ZipFile(missing, 'w') as archive:
            archive.writestr('TabEx/readme.txt', b'x')
        with self.assertRaises(updater.UpdateError):
            updater.extract_package(missing, str(self.root / 'out2'))


class ApplyTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)
        self.install = self.root / 'install'
        (self.install / 'TabEx_internal').mkdir(parents=True)
        (self.install / 'TabEx.exe').write_bytes(b'MZ-old')
        (self.install / 'TabEx_internal' / 'lib.dat').write_bytes(b'old-lib')
        (self.install / 'TabEx_config').mkdir()
        (self.install / 'TabEx_config' / 'config.json').write_text('{}', encoding='utf-8')
        self.staged = self.root / 'staged'
        (self.staged / 'TabEx_internal').mkdir(parents=True)
        (self.staged / 'TabEx.exe').write_bytes(b'MZ-new')
        (self.staged / 'TabEx_internal' / 'lib.dat').write_bytes(b'new-lib')

    def tearDown(self):
        self._tmp.cleanup()

    def test_apply_replaces_program_and_keeps_user_data(self):
        backup = updater.apply_update(str(self.staged), str(self.install))
        self.assertEqual((self.install / 'TabEx.exe').read_bytes(), b'MZ-new')
        self.assertEqual((self.install / 'TabEx_internal' / 'lib.dat').read_bytes(), b'new-lib')
        self.assertEqual((self.install / 'TabEx_config' / 'config.json').read_text(encoding='utf-8'), '{}')
        self.assertEqual((Path(backup) / 'TabEx.exe').read_bytes(), b'MZ-old')
        updater.cleanup_staging(str(self.install))
        self.assertFalse((self.install / updater.STAGING_DIR_NAME).exists())

    def test_apply_failure_rolls_back(self):
        real_copytree = updater.shutil.copytree

        def failing_copytree(source, destination, *args, **kwargs):
            real_copytree(source, destination, *args, **kwargs)
            raise OSError('disk full')

        with patch.object(updater.shutil, 'copytree', side_effect=failing_copytree):
            with self.assertRaises(OSError):
                updater.apply_update(str(self.staged), str(self.install))
        self.assertEqual((self.install / 'TabEx.exe').read_bytes(), b'MZ-old')
        self.assertEqual((self.install / 'TabEx_internal' / 'lib.dat').read_bytes(), b'old-lib')

    def test_status_roundtrip(self):
        updater._write_status(str(self.install), {'ok': True, 'version': '9.99'})
        self.assertEqual(updater.read_last_result(str(self.install)), {'ok': True, 'version': '9.99'})
        self.assertIsNone(updater.read_last_result(str(self.install)))

    def test_can_self_update_false_from_source(self):
        self.assertFalse(updater.can_self_update())


class ReleaseToolTests(unittest.TestCase):
    def test_sign_and_verify_release_folder(self):
        import sys
        sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))
        import release
        with tempfile.TemporaryDirectory() as directory:
            make_package(directory)
            with patch.object(signing, 'RELEASE_PUBLIC_KEYS', (PUBLIC,)):
                output = release.sign_release(Path(directory) / 'TabEx.zip', Path(directory) / 'out', SEED,
                                              '9.99', 'v9.99', 'notes')
                manifest = release.verify_release(output)
            self.assertEqual(manifest['notes'], 'notes')
            with self.assertRaises(SystemExit):
                release.sign_release(Path(directory) / 'TabEx.zip', Path(directory) / 'out2', os.urandom(32),
                                     '9.99', 'v9.99')

    def test_publish_uploads_into_draft_then_publishes(self):
        """新发布先建草稿，三个附件按 安装包 → 签名 → 清单 上传完，再转为正式发布。"""
        import argparse
        import sys
        import urllib.error
        sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))
        import release
        calls = []

        def github(method, url, token, data=None, content_type='application/json'):
            body = json.loads(data) if data and content_type == 'application/json' else None
            calls.append((method, url.rsplit('/', 2)[-2:], body))
            if method == 'GET':
                raise urllib.error.HTTPError(url, 404, 'Not Found', {}, None)
            if method == 'POST' and url.endswith('/releases'):
                return {'id': 7, 'draft': True, 'assets': [], 'upload_url': 'https://uploads/x/assets{?name}'}
            if method == 'PATCH':
                return {'id': 7, 'draft': False, 'html_url': 'https://example/v9.99'}
            return {}

        with tempfile.TemporaryDirectory() as directory:
            make_package(directory)
            with patch.object(signing, 'RELEASE_PUBLIC_KEYS', (PUBLIC,)):
                output = release.sign_release(Path(directory) / 'TabEx.zip', Path(directory) / 'out', SEED,
                                              '9.99', 'v9.99', 'notes')
                with patch.dict(os.environ, {'GITHUB_TOKEN': 'token'}), \
                        patch.object(release, '_github', side_effect=github), \
                        patch('builtins.print'):
                    release.cmd_publish(argparse.Namespace(output=output, draft=False))
        methods = [call[0] for call in calls]
        self.assertEqual(methods, ['GET', 'POST', 'POST', 'POST', 'POST', 'PATCH'])
        self.assertTrue(calls[1][2]['draft'])
        uploads = [call[1][-1] for call in calls[2:5]]
        self.assertEqual([name.split('=', 1)[1] for name in uploads],
                         [signing.PACKAGE_ASSET, signing.SIGNATURE_ASSET, signing.MANIFEST_ASSET])
        self.assertEqual(calls[-1][2], {'draft': False})


if __name__ == '__main__':
    unittest.main()
