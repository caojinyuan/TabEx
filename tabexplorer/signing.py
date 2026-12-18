"""Ed25519 签名（RFC 8032 纯 Python 实现）与发布清单校验。

发布流程用私钥对 TabEx-release.json 的原始字节签名，程序内置公钥校验签名后，
再用清单中的大小和 SHA-256 校验下载的安装包。私钥只保存在发布者本机或 CI 机密中，
从不进入仓库。纯 Python 实现无需额外依赖，单次校验约几十毫秒。
"""

import base64
import hashlib
import json

# 发布公钥（对应私钥保存在发布者的 %USERPROFILE%\.tabex\release-signing.key，见 docs/RELEASING.md）。
RELEASE_PUBLIC_KEYS = (
    '5e823bdd3f3f5bf20e6bfe69e50e073041aa51b68d3e7fc714521f74e9972011',
)

MANIFEST_ASSET = 'TabEx-release.json'
SIGNATURE_ASSET = 'TabEx-release.json.sig'
PACKAGE_ASSET = 'TabEx.zip'
MANIFEST_FORMAT = 1

_P = 2 ** 255 - 19
_Q = 2 ** 252 + 27742317777372353535851937790883648493


def _inv(x):
    return pow(x, _P - 2, _P)


_D = -121665 * _inv(121666) % _P
_SQRT_M1 = pow(2, (_P - 1) // 4, _P)


def _add(a, b):
    x1, y1, z1, t1 = a
    x2, y2, z2, t2 = b
    va = (y1 - x1) * (y2 - x2) % _P
    vb = (y1 + x1) * (y2 + x2) % _P
    vc = 2 * t1 * t2 * _D % _P
    vd = 2 * z1 * z2 % _P
    e, f, g, h = vb - va, vd - vc, vd + vc, vb + va
    return (e * f % _P, g * h % _P, f * g % _P, e * h % _P)


def _mul(scalar, point):
    result = (0, 1, 1, 0)
    while scalar > 0:
        if scalar & 1:
            result = _add(result, point)
        point = _add(point, point)
        scalar >>= 1
    return result


def _equal(a, b):
    return (a[0] * b[2] - b[0] * a[2]) % _P == 0 and (a[1] * b[2] - b[1] * a[2]) % _P == 0


def _recover_x(y, sign):
    if y >= _P:
        return None
    x2 = (y * y - 1) * _inv(_D * y * y + 1) % _P
    if x2 == 0:
        return None if sign else 0
    x = pow(x2, (_P + 3) // 8, _P)
    if (x * x - x2) % _P:
        x = x * _SQRT_M1 % _P
    if (x * x - x2) % _P:
        return None
    if (x & 1) != sign:
        x = _P - x
    return x


_GY = 4 * _inv(5) % _P
_GX = _recover_x(_GY, 0)
_G = (_GX, _GY, 1, _GX * _GY % _P)


def _compress(point):
    zinv = _inv(point[2])
    x, y = point[0] * zinv % _P, point[1] * zinv % _P
    return int.to_bytes(y | ((x & 1) << 255), 32, 'little')


def _decompress(data):
    if len(data) != 32:
        return None
    y = int.from_bytes(data, 'little')
    sign = y >> 255
    y &= (1 << 255) - 1
    x = _recover_x(y, sign)
    return None if x is None else (x, y, 1, x * y % _P)


def _expand(seed):
    digest = hashlib.sha512(seed).digest()
    scalar = int.from_bytes(digest[:32], 'little')
    scalar &= (1 << 254) - 8
    scalar |= 1 << 254
    return scalar, digest[32:]


def _hash_mod_q(data):
    return int.from_bytes(hashlib.sha512(data).digest(), 'little') % _Q


def public_key(seed):
    """32 字节私钥种子 -> 32 字节公钥。"""
    if len(seed) != 32:
        raise ValueError('Ed25519 seed must be 32 bytes')
    return _compress(_mul(_expand(seed)[0], _G))


def sign(seed, message):
    scalar, prefix = _expand(seed)
    encoded_public = _compress(_mul(scalar, _G))
    r = _hash_mod_q(prefix + message)
    encoded_r = _compress(_mul(r, _G))
    h = _hash_mod_q(encoded_r + encoded_public + message)
    return encoded_r + int.to_bytes((r + h * scalar) % _Q, 32, 'little')


def verify(public, message, signature):
    if len(public) != 32 or len(signature) != 64:
        return False
    point_a = _decompress(public)
    point_r = _decompress(signature[:32])
    if point_a is None or point_r is None:
        return False
    s = int.from_bytes(signature[32:], 'little')
    if s >= _Q:
        return False
    h = _hash_mod_q(signature[:32] + public + message)
    return _equal(_mul(s, _G), _add(point_r, _mul(h, point_a)))


def encode_signature(signature):
    return base64.b64encode(signature).decode('ascii') + '\n'


def decode_signature(text):
    if isinstance(text, bytes):
        text = text.decode('ascii', 'strict')
    signature = base64.b64decode(text.strip(), validate=True)
    if len(signature) != 64:
        raise ValueError('signature must be 64 bytes')
    return signature


class ManifestError(ValueError):
    pass


def verify_manifest(manifest_bytes, signature_text, public_keys=None):
    """校验签名并解析清单；失败抛出 ManifestError。返回 dict。"""
    keys = [key for key in (public_keys if public_keys is not None else RELEASE_PUBLIC_KEYS)
            if key]
    if not keys:
        raise ManifestError('no release public key is configured')
    try:
        signature = decode_signature(signature_text)
    except (ValueError, UnicodeError) as error:
        raise ManifestError(f'invalid signature encoding: {error}') from error
    if not any(verify(bytes.fromhex(key), manifest_bytes, signature) for key in keys):
        raise ManifestError('release signature does not match')
    try:
        manifest = json.loads(manifest_bytes.decode('utf-8'))
    except (UnicodeError, ValueError) as error:
        raise ManifestError(f'invalid manifest: {error}') from error
    if not isinstance(manifest, dict) or manifest.get('format') != MANIFEST_FORMAT:
        raise ManifestError('unsupported manifest format')
    package = manifest.get('package')
    if (manifest.get('app') != 'TabEx' or not isinstance(manifest.get('version'), str)
            or not isinstance(package, dict) or package.get('name') != PACKAGE_ASSET
            or not isinstance(package.get('size'), int) or package['size'] <= 0
            or not isinstance(package.get('sha256'), str) or len(package['sha256']) != 64):
        raise ManifestError('manifest is missing required fields')
    try:
        bytes.fromhex(package['sha256'])
    except ValueError as error:
        raise ManifestError('manifest sha256 is not hex') from error
    return manifest


def build_manifest(version, tag, package_size, package_sha256, notes='', published=''):
    """生成规范化清单字节（发布工具使用）。"""
    manifest = {
        'format': MANIFEST_FORMAT,
        'app': 'TabEx',
        'version': str(version),
        'tag': str(tag),
        'published': str(published),
        'notes': str(notes or ''),
        'package': {'name': PACKAGE_ASSET, 'size': int(package_size), 'sha256': str(package_sha256).lower()},
    }
    return (json.dumps(manifest, ensure_ascii=False, indent=2, sort_keys=True) + '\n').encode('utf-8')


def file_sha256(path, chunk=1024 * 1024):
    digest = hashlib.sha256()
    with open(path, 'rb') as handle:
        for block in iter(lambda: handle.read(chunk), b''):
            digest.update(block)
    return digest.hexdigest()
