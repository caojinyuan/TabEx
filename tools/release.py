"""TabEx release tooling: signing key management, manifest signing and GitHub upload.

    python tools/release.py keygen            # once per publisher; prints the public key to embed
    python tools/release.py sign              # after 3_release.bat: writes artifacts/release/*
    python tools/release.py verify [dir]      # re-check a signed release folder
    python tools/release.py publish --notes docs/notes.md   # upload to GitHub (needs GITHUB_TOKEN)

The private key never enters the repository. It is read from TABEX_SIGNING_KEY (hex seed, for CI)
or from %USERPROFILE%\\.tabex\\release-signing.key. See docs/RELEASING.md.
"""

import argparse
import json
import os
from pathlib import Path
import shutil
import sys
import time
import urllib.error
import urllib.parse
import urllib.request

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from tabexplorer import signing  # noqa: E402

REPO = 'caojinyuan/TabEx'
DEFAULT_KEY = Path.home() / '.tabex' / 'release-signing.key'


def read_version(root=ROOT):
    for line in (Path(root) / 'TabEx.py').read_text(encoding='utf-8-sig').splitlines():
        if line.startswith('APP_VERSION = '):
            return line.split('=', 1)[1].strip().strip('"\'')
    raise SystemExit('APP_VERSION not found')


def load_seed(path=None):
    text = os.environ.get('TABEX_SIGNING_KEY', '').strip()
    if not text:
        key_path = Path(path) if path else DEFAULT_KEY
        if not key_path.is_file():
            raise SystemExit(f'Signing key not found: {key_path}. Run "python tools/release.py keygen" '
                             'or set TABEX_SIGNING_KEY.')
        text = key_path.read_text(encoding='ascii').strip()
    seed = bytes.fromhex(text)
    if len(seed) != 32:
        raise SystemExit('Signing key must be 32 bytes of hex')
    return seed


def cmd_keygen(options):
    key_path = Path(options.key) if options.key else DEFAULT_KEY
    if key_path.exists() and not options.force:
        seed = load_seed(key_path)
        print(f'Key already exists: {key_path}')
    else:
        key_path.parent.mkdir(parents=True, exist_ok=True)
        seed = os.urandom(32)
        key_path.write_text(seed.hex() + '\n', encoding='ascii')
        print(f'New signing key written to {key_path}. Back it up offline; never commit it.')
    print('Public key (put it in tabexplorer/signing.py RELEASE_PUBLIC_KEYS):')
    print(signing.public_key(seed).hex())
    return 0


def sign_release(package, output, seed, version, tag, notes=''):
    package = Path(package)
    if not package.is_file():
        raise SystemExit(f'Package not found: {package}. Run 3_release.bat first.')
    public = signing.public_key(seed).hex()
    if public not in signing.RELEASE_PUBLIC_KEYS:
        raise SystemExit('This key does not match RELEASE_PUBLIC_KEYS in tabexplorer/signing.py; '
                         'clients would reject the release.')
    output = Path(output)
    output.mkdir(parents=True, exist_ok=True)
    target_package = output / signing.PACKAGE_ASSET
    if package.resolve() != target_package.resolve():
        shutil.copy2(package, target_package)
    manifest = signing.build_manifest(version, tag, target_package.stat().st_size,
                                      signing.file_sha256(target_package), notes=notes,
                                      published=time.strftime('%Y-%m-%dT%H:%M:%SZ', time.gmtime()))
    (output / signing.MANIFEST_ASSET).write_bytes(manifest)
    (output / signing.SIGNATURE_ASSET).write_text(signing.encode_signature(signing.sign(seed, manifest)),
                                                  encoding='ascii')
    verify_release(output)
    return output


def verify_release(directory):
    directory = Path(directory)
    manifest_bytes = (directory / signing.MANIFEST_ASSET).read_bytes()
    signature = (directory / signing.SIGNATURE_ASSET).read_text(encoding='ascii')
    manifest = signing.verify_manifest(manifest_bytes, signature)
    package = directory / signing.PACKAGE_ASSET
    if package.stat().st_size != manifest['package']['size']:
        raise SystemExit('Package size does not match the manifest')
    if signing.file_sha256(package) != manifest['package']['sha256']:
        raise SystemExit('Package SHA-256 does not match the manifest')
    print(f'OK: TabEx {manifest["version"]} ({manifest["tag"]}) signature and package verified.')
    return manifest


def cmd_sign(options):
    version = read_version()
    notes = Path(options.notes).read_text(encoding='utf-8') if options.notes else ''
    sign_release(options.package or ROOT / 'TabEx.zip', options.output, load_seed(options.key),
                 version, options.tag or f'v{version}', notes)
    return 0


def cmd_verify(options):
    verify_release(options.directory)
    return 0


def _github(method, url, token, data=None, content_type='application/json'):
    request = urllib.request.Request(url, data=data, method=method, headers={
        'Authorization': f'Bearer {token}', 'Accept': 'application/vnd.github+json',
        'User-Agent': 'TabEx-release', 'Content-Type': content_type})
    with urllib.request.urlopen(request, timeout=600) as response:
        body = response.read()
    return json.loads(body.decode('utf-8')) if body else {}


def cmd_publish(options):
    token = os.environ.get('GITHUB_TOKEN') or os.environ.get('GH_TOKEN')
    if not token:
        raise SystemExit('Set GITHUB_TOKEN (repo scope) to publish, or upload artifacts/release/* manually.')
    directory = Path(options.output)
    manifest = verify_release(directory)
    tag = manifest['tag']
    api = f'https://api.github.com/repos/{REPO}'
    try:
        release = _github('GET', f'{api}/releases/tags/{urllib.parse.quote(tag)}', token)
    except urllib.error.HTTPError as error:
        if error.code != 404:
            raise
        # 先建草稿，附件传完再转为正式发布：否则发布页和“最新版本”接口会短暂指向没有附件的发布，
        # 这期间点“检查更新”的客户端会看到“未附带签名清单”。
        body = json.dumps({'tag_name': tag, 'name': tag, 'body': manifest.get('notes', ''),
                           'draft': True}).encode('utf-8')
        release = _github('POST', f'{api}/releases', token, body)
    existing = {asset['name']: asset['id'] for asset in release.get('assets', [])}
    upload = release['upload_url'].split('{', 1)[0]
    # Package first and manifest last, so clients never see a manifest whose package is missing.
    for name in (signing.PACKAGE_ASSET, signing.SIGNATURE_ASSET, signing.MANIFEST_ASSET):
        if name in existing:
            _github('DELETE', f'{api}/releases/assets/{existing[name]}', token)
        data = (directory / name).read_bytes()
        kind = 'application/zip' if name.endswith('.zip') else 'application/octet-stream'
        _github('POST', f'{upload}?name={urllib.parse.quote(name)}', token, data, kind)
        print(f'uploaded {name} ({len(data)} bytes)')
    if release.get('draft') and not options.draft:
        release = _github('PATCH', f'{api}/releases/{release["id"]}', token,
                          json.dumps({'draft': False}).encode('utf-8'))
    print(release.get('html_url', ''))
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('--key', help='private key file (default %(default)s)', default=None)
    sub = parser.add_subparsers(dest='command', required=True)
    keygen = sub.add_parser('keygen')
    keygen.add_argument('--force', action='store_true')
    keygen.set_defaults(func=cmd_keygen)
    sign = sub.add_parser('sign')
    sign.add_argument('--package', type=Path)
    sign.add_argument('--output', type=Path, default=ROOT / 'artifacts' / 'release')
    sign.add_argument('--tag')
    sign.add_argument('--notes', help='markdown file with release notes')
    sign.set_defaults(func=cmd_sign)
    verify = sub.add_parser('verify')
    verify.add_argument('directory', nargs='?', type=Path, default=ROOT / 'artifacts' / 'release')
    verify.set_defaults(func=cmd_verify)
    publish = sub.add_parser('publish')
    publish.add_argument('--output', type=Path, default=ROOT / 'artifacts' / 'release')
    publish.add_argument('--draft', action='store_true')
    publish.set_defaults(func=cmd_publish)
    options = parser.parse_args(argv)
    try:
        return options.func(options)
    except signing.ManifestError as error:
        print(f'Verification failed: {error}', file=sys.stderr)
        return 1


if __name__ == '__main__':
    sys.exit(main())
