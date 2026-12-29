"""应用内更新：获取签名清单、下载并校验安装包、暂存解压、在程序退出后替换文件。

不依赖 Qt；`apply_main` 由暂存目录中新版本的 TabEx.exe 以 `--apply-update` 启动，
等待旧进程退出后备份并替换安装目录中的 TabEx.exe 与 TabEx_internal，失败时回滚，
最后重新启动新版本。
"""

import json
import os
import shutil
import subprocess
import sys
import time
import zipfile

from . import signing

REPO_API = "https://api.github.com/repos/caojinyuan/TabEx/releases/latest"
DOWNLOAD_PREFIX = "https://github.com/caojinyuan/TabEx/releases/download/"
STAGING_DIR_NAME = '.tabex-update'
PROGRAM_ITEMS = ('TabEx.exe', 'TabEx_internal')
MAX_MANIFEST_BYTES = 256 * 1024
MAX_PACKAGE_BYTES = 1024 * 1024 * 1024


class UpdateError(RuntimeError):
    pass


class UpdateCancelled(UpdateError):
    pass


def _user_agent():
    from .constants import APP_VERSION
    return f'TabEx/{APP_VERSION}'


def _open(url, timeout=20, headers=None):
    import urllib.request
    request = urllib.request.Request(url, headers={'User-Agent': _user_agent(), **(headers or {})})
    return urllib.request.urlopen(request, timeout=timeout)


def _read_limited(url, limit, timeout=20, headers=None):
    with _open(url, timeout=timeout, headers=headers) as response:
        data = response.read(limit + 1)
    if len(data) > limit:
        raise UpdateError(f'response from {url} is too large')
    return data


def release_assets(release):
    """{资产名: 下载地址}，只接受本仓库发布下载地址。"""
    assets = {}
    for asset in release.get('assets') or ():
        name = asset.get('name') if isinstance(asset, dict) else None
        url = asset.get('browser_download_url') if isinstance(asset, dict) else None
        if isinstance(name, str) and isinstance(url, str) and url.startswith(DOWNLOAD_PREFIX):
            assets[name] = url
    return assets


def fetch_signed_manifest(release, public_keys=None, timeout=20):
    """读取发布中的签名清单；发布不含清单时返回 None，签名无效时抛出 UpdateError。"""
    assets = release_assets(release)
    if signing.MANIFEST_ASSET not in assets or signing.SIGNATURE_ASSET not in assets:
        return None
    if signing.PACKAGE_ASSET not in assets:
        raise UpdateError('release has a manifest but no package')
    manifest_bytes = _read_limited(assets[signing.MANIFEST_ASSET], MAX_MANIFEST_BYTES, timeout)
    signature = _read_limited(assets[signing.SIGNATURE_ASSET], 4096, timeout)
    try:
        manifest = signing.verify_manifest(manifest_bytes, signature, public_keys)
    except signing.ManifestError as error:
        raise UpdateError(str(error)) from error
    manifest = dict(manifest)
    manifest['package_url'] = assets[signing.PACKAGE_ASSET]
    return manifest


def install_dir():
    return os.path.dirname(os.path.abspath(sys.executable))


def can_self_update():
    """仅打包后的目录版（TabEx.exe + TabEx_internal）支持原地替换。"""
    if not getattr(sys, 'frozen', False):
        return False
    base = install_dir()
    return (os.path.basename(sys.executable).lower() == 'tabex.exe'
            and os.path.isdir(os.path.join(base, 'TabEx_internal')) and os.access(base, os.W_OK))


def staging_root(base=None):
    return os.path.join(base or install_dir(), STAGING_DIR_NAME)


def download_package(manifest, destination_dir, progress=None, cancelled=None, timeout=30, max_bytes_per_s=0):
    """下载到 destination_dir/TabEx.zip.part，校验大小与 SHA-256 后改名；返回最终路径。

    已存在且校验通过的完整包直接复用；progress(done, total) 在下载线程中回调。"""
    import hashlib
    package = manifest['package']
    expected_size, expected_hash = package['size'], package['sha256'].lower()
    if expected_size > MAX_PACKAGE_BYTES:
        raise UpdateError('package is too large')
    os.makedirs(destination_dir, exist_ok=True)
    final = os.path.join(destination_dir, signing.PACKAGE_ASSET)
    if os.path.isfile(final) and os.path.getsize(final) == expected_size \
            and signing.file_sha256(final) == expected_hash:
        if progress:
            progress(expected_size, expected_size)
        return final
    partial = final + '.part'
    digest = hashlib.sha256()
    done = 0
    started = time.monotonic()
    try:
        with _open(manifest['package_url'], timeout=timeout) as response, open(partial, 'wb') as target:
            while True:
                if cancelled and cancelled():
                    raise UpdateCancelled('download cancelled')
                block = response.read(256 * 1024)
                if not block:
                    break
                done += len(block)
                if done > expected_size:
                    raise UpdateError('package is larger than the manifest says')
                digest.update(block)
                target.write(block)
                if progress:
                    progress(done, expected_size)
                if max_bytes_per_s > 0:
                    ahead = done / max_bytes_per_s - (time.monotonic() - started)
                    if ahead > 0:
                        time.sleep(min(ahead, 1.0))
        if done != expected_size:
            raise UpdateError(f'download incomplete ({done} of {expected_size} bytes)')
        if digest.hexdigest() != expected_hash:
            raise UpdateError('package SHA-256 does not match the signed manifest')
        os.replace(partial, final)
    finally:
        if os.path.exists(partial):
            try:
                os.remove(partial)
            except OSError:
                pass
    return final


def extract_package(package_path, destination_dir):
    """解压到 destination_dir/TabEx；拒绝路径穿越和缺少程序文件的包。返回程序目录。"""
    target_root = os.path.join(destination_dir, 'TabEx')
    if os.path.isdir(target_root):
        shutil.rmtree(target_root)
    base = os.path.realpath(destination_dir)
    with zipfile.ZipFile(package_path) as archive:
        for member in archive.infolist():
            name = member.filename.replace('\\', '/')
            if not name.startswith('TabEx/') or name.startswith('/') or '..' in name.split('/'):
                raise UpdateError(f'unexpected entry in package: {member.filename}')
            resolved = os.path.realpath(os.path.join(destination_dir, name))
            if os.path.commonpath([base, resolved]) != base:
                raise UpdateError(f'unsafe entry in package: {member.filename}')
        archive.extractall(destination_dir)
    for item in PROGRAM_ITEMS:
        if not os.path.exists(os.path.join(target_root, item)):
            raise UpdateError(f'package does not contain {item}')
    return target_root


def prepare_update(manifest, progress=None, cancelled=None, base=None):
    """下载、校验并解压；返回暂存的新程序目录。"""
    version_dir = os.path.join(staging_root(base), 'v' + ''.join(
        ch for ch in manifest['version'] if ch.isalnum() or ch in '._-'))
    package = download_package(manifest, version_dir, progress=progress, cancelled=cancelled)
    return extract_package(package, version_dir)


def launch_applier(staged_dir, target_dir=None, pid=None, restart=True):
    """启动暂存目录中的新版本来完成替换；调用方随后应退出程序。"""
    executable = os.path.join(staged_dir, 'TabEx.exe')
    if not os.path.isfile(executable):
        raise UpdateError('staged executable is missing')
    command = [executable, '--apply-update', '--pid', str(pid or os.getpid()),
               '--target', target_dir or install_dir()]
    if not restart:
        command.append('--no-restart')
    flags = getattr(subprocess, 'DETACHED_PROCESS', 0) | getattr(subprocess, 'CREATE_NEW_PROCESS_GROUP', 0)
    subprocess.Popen(command, cwd=staged_dir, close_fds=True, creationflags=flags,
                     stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return command


def cleanup_staging(base=None, keep=None):
    """启动时清理旧的暂存与备份目录（失败忽略）。"""
    root = staging_root(base)
    if not os.path.isdir(root):
        return
    for name in os.listdir(root):
        path = os.path.join(root, name)
        if keep and os.path.normcase(os.path.abspath(path)) == os.path.normcase(os.path.abspath(keep)):
            continue
        try:
            shutil.rmtree(path) if os.path.isdir(path) else os.remove(path)
        except OSError:
            pass
    try:
        os.rmdir(root)
    except OSError:
        pass


def _wait_for_process_exit(pid, timeout):
    if not pid:
        return True
    import ctypes
    kernel32 = ctypes.windll.kernel32
    SYNCHRONIZE = 0x00100000
    handle = kernel32.OpenProcess(SYNCHRONIZE, False, int(pid))
    if not handle:
        return True
    try:
        return kernel32.WaitForSingleObject(handle, int(timeout * 1000)) == 0
    finally:
        kernel32.CloseHandle(handle)


def _replace_with_retry(source, target, attempts=40):
    for attempt in range(attempts):
        try:
            os.replace(source, target)
            return
        except PermissionError:
            if attempt == attempts - 1:
                raise
            time.sleep(0.25)


def apply_update(staged_dir, target_dir, log=None):
    """把暂存目录中的程序文件替换到 target_dir；任一步失败都恢复原文件。"""
    log = log or (lambda message: None)
    backup = os.path.join(target_dir, STAGING_DIR_NAME, 'backup-' + time.strftime('%Y%m%d-%H%M%S'))
    os.makedirs(backup, exist_ok=True)
    moved, installed = [], []
    try:
        for item in PROGRAM_ITEMS:
            current = os.path.join(target_dir, item)
            if os.path.lexists(current):
                _replace_with_retry(current, os.path.join(backup, item))
                moved.append(item)
                log(f'backed up {item}')
        for item in PROGRAM_ITEMS:
            source = os.path.join(staged_dir, item)
            destination = os.path.join(target_dir, item)
            installed.append(item)
            if os.path.isdir(source):
                shutil.copytree(source, destination)
            else:
                shutil.copy2(source, destination)
            log(f'installed {item}')
    except BaseException as error:
        log(f'install failed: {error!r}; rolling back')
        for item in installed:
            destination = os.path.join(target_dir, item)
            try:
                if os.path.isdir(destination) and not os.path.islink(destination):
                    shutil.rmtree(destination)
                elif os.path.lexists(destination):
                    os.remove(destination)
            except OSError as cleanup_error:
                log(f'cleanup of {item} failed: {cleanup_error!r}')
        for item in moved:
            try:
                _replace_with_retry(os.path.join(backup, item), os.path.join(target_dir, item))
            except OSError as restore_error:
                log(f'RESTORE FAILED for {item}: {restore_error!r}; backup kept at {backup}')
        raise
    return backup


def _write_status(target_dir, status):
    try:
        os.makedirs(os.path.join(target_dir, STAGING_DIR_NAME), exist_ok=True)
        with open(os.path.join(target_dir, STAGING_DIR_NAME, 'last-result.json'), 'w', encoding='utf-8') as handle:
            json.dump(status, handle, ensure_ascii=False)
    except OSError:
        pass


def read_last_result(base=None):
    """读取并删除上次更新结果（启动后提示用户）。"""
    path = os.path.join(staging_root(base), 'last-result.json')
    try:
        with open(path, encoding='utf-8') as handle:
            result = json.load(handle)
    except (OSError, ValueError):
        return None
    try:
        os.remove(path)
    except OSError:
        pass
    return result if isinstance(result, dict) else None


def apply_main(argv):
    """`TabEx.exe --apply-update --pid N --target DIR [--no-restart]`，在暂存目录中运行。"""
    import argparse
    parser = argparse.ArgumentParser(prog='TabEx --apply-update')
    parser.add_argument('--pid', type=int, default=0)
    parser.add_argument('--target', required=True)
    parser.add_argument('--no-restart', action='store_true')
    options = parser.parse_args(argv)
    staged = os.path.dirname(os.path.abspath(sys.executable))
    target = os.path.abspath(options.target)
    log_path = os.path.join(target, 'TabEx_logs', 'update.log')

    def log(message):
        try:
            os.makedirs(os.path.dirname(log_path), exist_ok=True)
            with open(log_path, 'a', encoding='utf-8') as handle:
                handle.write(f'{time.strftime("%Y-%m-%d %H:%M:%S")} {message}\n')
        except OSError:
            pass

    if os.path.normcase(staged) == os.path.normcase(target):
        log('refusing to apply an update onto itself')
        return 2
    log(f'applying update from {staged} to {target}')
    if not _wait_for_process_exit(options.pid, 120):
        log('previous instance did not exit in time')
        _write_status(target, {'ok': False, 'error': 'previous instance did not exit'})
        return 3
    # 工时记录进程也从安装目录运行，不退出会占用 TabEx_internal；替换完成后重新启动。
    from . import worktime
    agent_running = worktime.stop_agent(os.environ.get('TABEX_DATA_DIR') or target)
    try:
        from .constants import APP_VERSION
        apply_update(staged, target, log)
        status = {'ok': True, 'version': APP_VERSION}
        log(f'update to {APP_VERSION} complete')
    except Exception as error:
        status = {'ok': False, 'error': f'{type(error).__name__}: {error}'}
    _write_status(target, status)
    if agent_running:
        try:
            worktime.launch_agent([os.path.join(target, 'TabEx.exe'), worktime.AGENT_ARGUMENT])
        except OSError as error:
            log(f'work-hours recorder restart failed: {error!r}')
    if not options.no_restart:
        executable = os.path.join(target, 'TabEx.exe')
        try:
            subprocess.Popen([executable], cwd=target, close_fds=True,
                             creationflags=getattr(subprocess, 'DETACHED_PROCESS', 0))
        except OSError as error:
            log(f'restart failed: {error!r}')
    return 0 if status['ok'] else 1
