"""强制删除（Alt+Delete）：不进回收站、不逐项询问。

处理顺序：清除只读/隐藏/系统属性后重试；仍因“拒绝访问”或“被占用”失败的项目，统一交给一次
管理员授权（UAC，系统强制，无法绕过）的辅助进程：对失败项逐个接管所有权并授予管理员完全控制后再删，
仍被占用的文件登记为“重启后删除”。目录链接（Junction / 符号链接）只删除链接本身，从不进入链接目标；
驱动器根目录与 Windows 系统目录等受保护位置直接跳过。
"""

import base64
import ctypes
import json
import os
import subprocess
import sys
import tempfile
import time
from ctypes import wintypes

ERROR_ACCESS_DENIED = 5
ERROR_SHARING_VIOLATION = 32
ERROR_LOCK_VIOLATION = 33
ERROR_DIR_NOT_EMPTY = 145
ERROR_CANCELLED = 1223
RETRYABLE_ERRORS = (ERROR_ACCESS_DENIED, ERROR_SHARING_VIOLATION, ERROR_LOCK_VIOLATION)
IN_USE_ERRORS = (ERROR_SHARING_VIOLATION, ERROR_LOCK_VIOLATION)
FILE_ATTRIBUTE_DIRECTORY = 0x10
FILE_ATTRIBUTE_REPARSE_POINT = 0x400
FILE_ATTRIBUTE_NORMAL = 0x80
MOVEFILE_DELAY_UNTIL_REBOOT = 0x4
MAX_ELEVATED_ARGUMENT_CHARS = 30000
_NO_WINDOW = getattr(subprocess, 'CREATE_NO_WINDOW', 0x08000000)


class ForceDeleteResult:
    def __init__(self):
        self.status = {}        # 顶层路径 -> 'deleted' | 'reboot' | 'failed' | 'protected'
        self.errors = {}        # 顶层路径 -> [(子路径, winerror, 说明)]
        self.reboot = []        # 已登记为重启后删除的路径

    def needs_elevation(self):
        return [path for path, state in self.status.items() if state == 'failed'
                and any(code in RETRYABLE_ERRORS for _sub, code, _msg in self.errors.get(path, ()))]

    def to_json(self):
        return {'status': self.status, 'errors': {key: [list(item) for item in value]
                                                  for key, value in self.errors.items()},
                'reboot': self.reboot}

    def merge_json(self, data):
        for path, state in (data.get('status') or {}).items():
            if path in self.status:
                self.status[path] = state
                self.errors[path] = [tuple(item) for item in (data.get('errors') or {}).get(path, [])]
        self.reboot.extend(data.get('reboot') or [])


def is_admin():
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except (AttributeError, OSError):
        return False


def protected_reason(path):
    """返回不允许强制删除的原因；允许时返回 None。"""
    absolute = os.path.abspath(path)
    norm = os.path.normcase(absolute).rstrip('\\/')
    drive = os.path.normcase(os.path.splitdrive(absolute)[0]).rstrip('\\/')
    if not norm or norm == drive:
        return 'root'
    exact, subtree = set(), set()
    for name in ('ProgramFiles', 'ProgramFiles(x86)', 'ProgramW6432', 'ProgramData', 'USERPROFILE', 'PUBLIC',
                 'APPDATA', 'LOCALAPPDATA'):
        value = os.environ.get(name)
        if value:
            exact.add(os.path.normcase(os.path.abspath(value)).rstrip('\\/'))
    users = os.path.dirname(os.environ.get('USERPROFILE', '') or '')
    if users:
        exact.add(os.path.normcase(os.path.abspath(users)).rstrip('\\/'))
    system_root = os.environ.get('SystemRoot') or os.environ.get('windir')
    if system_root:
        subtree.add(os.path.normcase(os.path.abspath(system_root)).rstrip('\\/'))
    if norm in exact:
        return 'system'
    if any(norm == root or norm.startswith(root + os.sep) for root in subtree):
        return 'system'
    return None


def _long(path):
    absolute = os.path.abspath(path)
    if absolute.startswith('\\\\?\\'):
        return absolute
    if absolute.startswith('\\\\'):
        return '\\\\?\\UNC\\' + absolute[2:]
    return '\\\\?\\' + absolute


def _short(path):
    if path.startswith('\\\\?\\UNC\\'):
        return '\\\\' + path[8:]
    if path.startswith('\\\\?\\'):
        return path[4:]
    return path


def _winerror(error):
    return getattr(error, 'winerror', None) or getattr(error, 'errno', None) or 0


def _make_writable(path):
    try:
        ctypes.windll.kernel32.SetFileAttributesW(path, FILE_ATTRIBUTE_NORMAL)
    except (AttributeError, OSError):
        pass


def _grant_access(path):
    """管理员进程内：接管单个条目的所有权并授予 Administrators 完全控制（不递归，不跟随链接）。"""
    display = _short(path)
    for command in (['takeown', '/f', display, '/a'],
                    ['icacls', display, '/grant', '*S-1-5-32-544:F', '/c', '/q', '/l']):
        try:
            subprocess.run(command, check=False, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                           stdin=subprocess.DEVNULL, creationflags=_NO_WINDOW, timeout=30)
        except (OSError, subprocess.SubprocessError):
            pass


def _schedule_reboot_delete(path):
    try:
        return bool(ctypes.windll.kernel32.MoveFileExW(path, None, MOVEFILE_DELAY_UNTIL_REBOOT))
    except (AttributeError, OSError):
        return False


class _Deleter:
    def __init__(self, elevated=False, cancel=None):
        self.elevated = elevated
        self.cancel = cancel or (lambda: False)
        self.errors = []
        self.reboot = []

    def _check_cancel(self):
        if self.cancel():
            raise RuntimeError("FILE_OP_CANCELLED")

    def remove(self, path, is_dir):
        last = None
        for attempt in range(4):
            try:
                (os.rmdir if is_dir else os.remove)(path)
                return True
            except FileNotFoundError:
                return True
            except OSError as error:
                last = error
                code = _winerror(error)
                _make_writable(path)
                if code == ERROR_ACCESS_DENIED and self.elevated and attempt == 1:
                    _grant_access(path)
                elif code in IN_USE_ERRORS:
                    time.sleep(0.1 * (attempt + 1))
        code = _winerror(last)
        if self.elevated and code in RETRYABLE_ERRORS + (ERROR_DIR_NOT_EMPTY,) and _schedule_reboot_delete(path):
            self.reboot.append(_short(path))
            return True
        self.errors.append((_short(path), code, str(getattr(last, 'strerror', '') or last)))
        return False

    def delete_dir(self, path):
        self._check_cancel()
        try:
            entries = list(os.scandir(path))
        except OSError as error:
            if self.elevated and _winerror(error) == ERROR_ACCESS_DENIED:
                _grant_access(path)
                try:
                    entries = list(os.scandir(path))
                except OSError as again:
                    self.errors.append((_short(path), _winerror(again), str(again.strerror or again)))
                    entries = []
            else:
                self.errors.append((_short(path), _winerror(error), str(error.strerror or error)))
                entries = []
        for entry in entries:
            self._check_cancel()
            try:
                attributes = entry.stat(follow_symlinks=False).st_file_attributes
            except OSError:
                attributes = 0
            is_dir = bool(attributes & FILE_ATTRIBUTE_DIRECTORY)
            if attributes & FILE_ATTRIBUTE_REPARSE_POINT:
                self.remove(entry.path, is_dir)
            elif is_dir:
                self.delete_dir(entry.path)
            else:
                self.remove(entry.path, False)
        return self.remove(path, True)

    def delete(self, path):
        target = _long(path)
        try:
            attributes = os.lstat(target).st_file_attributes
        except FileNotFoundError:
            return True
        except OSError as error:
            self.errors.append((path, _winerror(error), str(error.strerror or error)))
            return False
        is_dir = bool(attributes & FILE_ATTRIBUTE_DIRECTORY)
        if attributes & FILE_ATTRIBUTE_REPARSE_POINT or not is_dir:
            return self.remove(target, is_dir)
        return self.delete_dir(target)


def delete_paths(paths, elevated=False, cancel=None, on_item_done=None):
    result = ForceDeleteResult()
    for path in paths:
        if protected_reason(path):
            result.status[path] = 'protected'
            result.errors[path] = [(path, 0, 'protected')]
        else:
            deleter = _Deleter(elevated, cancel)
            deleter.delete(path)
            result.reboot.extend(deleter.reboot)
            gone = not os.path.lexists(path)
            if gone:
                result.status[path] = 'deleted'
            elif deleter.reboot and not deleter.errors:
                result.status[path] = 'reboot'
            else:
                result.status[path] = 'failed'
                result.errors[path] = deleter.errors or [(path, 0, 'unknown')]
        if on_item_done is not None:
            on_item_done(path)
    return result


def locking_processes(paths, limit=20):
    """用 Restart Manager 查询占用这些文件的程序名称；失败时返回空列表。"""

    class RM_UNIQUE_PROCESS(ctypes.Structure):
        _fields_ = [('dwProcessId', wintypes.DWORD), ('ProcessStartTime', wintypes.FILETIME)]

    class RM_PROCESS_INFO(ctypes.Structure):
        _fields_ = [('Process', RM_UNIQUE_PROCESS), ('strAppName', wintypes.WCHAR * 256),
                    ('strServiceShortName', wintypes.WCHAR * 64), ('ApplicationType', ctypes.c_int),
                    ('AppStatus', wintypes.ULONG), ('TSSessionId', wintypes.DWORD), ('bRestartable', wintypes.BOOL)]

    files = [path for path in paths if path][:limit]
    if not files:
        return []
    try:
        manager = ctypes.windll.rstrtmgr
    except (AttributeError, OSError):
        return []
    session, key = wintypes.DWORD(), ctypes.create_unicode_buffer(64)
    if manager.RmStartSession(ctypes.byref(session), 0, key):
        return []
    try:
        array = (wintypes.LPCWSTR * len(files))(*files)
        if manager.RmRegisterResources(session, len(files), array, 0, None, 0, None):
            return []
        needed, count, reasons = wintypes.UINT(0), wintypes.UINT(0), wintypes.DWORD(0)
        code = manager.RmGetList(session, ctypes.byref(needed), ctypes.byref(count), None, ctypes.byref(reasons))
        if code not in (0, 234) or not needed.value:
            return []
        infos = (RM_PROCESS_INFO * needed.value)()
        count = wintypes.UINT(needed.value)
        if manager.RmGetList(session, ctypes.byref(needed), ctypes.byref(count), infos, ctypes.byref(reasons)):
            return []
        return sorted({infos[index].strAppName for index in range(count.value) if infos[index].strAppName})
    finally:
        manager.RmEndSession(session)


def _helper_command(extra):
    command = [sys.executable]
    if not getattr(sys, 'frozen', False):
        command.append(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'TabEx.py'))
    return command + extra


def run_elevated(paths, cancel=None):
    """以管理员身份删除 paths（会弹出一次 UAC）。返回结果字典；用户拒绝授权或无法启动时返回 None。"""
    encoded = base64.urlsafe_b64encode(json.dumps(paths, ensure_ascii=True).encode('ascii')).decode('ascii')
    if len(encoded) > MAX_ELEVATED_ARGUMENT_CHARS:
        return None
    directory = tempfile.mkdtemp(prefix='tabex-force-delete-')
    result_path = os.path.join(directory, 'result.json')
    command = _helper_command(['--force-delete-elevated', encoded, result_path])
    try:
        import win32con
        import win32event
        import win32process
        from win32com.shell import shell, shellcon
        try:
            info = shell.ShellExecuteEx(fMask=shellcon.SEE_MASK_NOCLOSEPROCESS, lpVerb='runas', lpFile=command[0],
                                        lpParameters=subprocess.list2cmdline(command[1:]), nShow=win32con.SW_HIDE)
        except Exception as error:
            if getattr(error, 'winerror', None) == ERROR_CANCELLED:
                return None
            raise
        handle = info['hProcess']
        try:
            while win32event.WaitForSingleObject(handle, 300) == win32event.WAIT_TIMEOUT:
                if cancel is not None and cancel():
                    break
            if win32process.GetExitCodeProcess(handle) == 259:
                return None
        finally:
            handle.Close()
        with open(result_path, encoding='utf-8') as stream:
            return json.load(stream)
    except (ImportError, OSError, ValueError):
        return None
    finally:
        for name in (result_path,):
            try:
                os.remove(name)
            except OSError:
                pass
        try:
            os.rmdir(directory)
        except OSError:
            pass


def elevated_main(argv):
    if len(argv) != 2:
        return 2
    paths = json.loads(base64.urlsafe_b64decode(argv[0].encode('ascii')).decode('ascii'))
    if not isinstance(paths, list) or not all(isinstance(path, str) for path in paths):
        return 2
    result = delete_paths(paths, elevated=True)
    with open(argv[1], 'w', encoding='utf-8') as stream:
        json.dump(result.to_json(), stream, ensure_ascii=False)
    return 0
