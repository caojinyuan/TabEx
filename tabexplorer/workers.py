"""后台线程：Git 状态、目录大小检查与诊断包导出。"""

import os
import subprocess
import time
from functools import lru_cache

from PyQt5.QtCore import pyqtSignal, QMutex, QThread

from .status_tip import StatusTip
from .i18n import tr
from .constants import FOLDER_CHECK_TIMEOUT, LARGE_FOLDER_THRESHOLD
from .debuglog import debug_print


class OpenPathWorker(QThread):
    completed = pyqtSignal(str, str)

    def __init__(self, path, parent=None):
        super().__init__(parent)
        self.path = path

    def run(self):
        try:
            path = self.path
            if not path.startswith(('shell:', '::')):
                path = os.path.abspath(path)
                if os.path.isfile(path):
                    path = os.path.dirname(path)
                if not os.path.isdir(path):
                    raise FileNotFoundError(path)
            if not self.isInterruptionRequested():
                self.completed.emit(path, '')
        except OSError as error:
            if not self.isInterruptionRequested():
                self.completed.emit('', str(error))


@lru_cache(maxsize=4096)
def _name_initials(name):
    from pypinyin import Style, lazy_pinyin
    return ''.join(lazy_pinyin(name, style=Style.FIRST_LETTER)).casefold()


class QuickFindWorker(QThread):
    completed = pyqtSignal(str, object, str)

    def __init__(self, directory, keyword, limit=200, parent=None):
        super().__init__(parent)
        self.directory = directory
        self.keyword = keyword.casefold()
        self.limit = limit

    def run(self):
        matches, error = [], ''
        try:
            with os.scandir(self.directory) as entries:
                for entry in entries:
                    if self.isInterruptionRequested():
                        return
                    if (self.keyword in entry.name.casefold()
                            or (self.keyword.isascii() and not entry.name.isascii()
                                and self.keyword in _name_initials(entry.name))):
                        matches.append(entry.path)
                        if len(matches) >= self.limit:
                            break
            matches.sort(key=lambda path: os.path.basename(path).casefold())
        except (ImportError, OSError) as exception:
            error = str(exception)
        if not self.isInterruptionRequested():
            self.completed.emit(self.directory, matches, error)


class DiagnosticExportWorker(QThread):
    def __init__(self, diagnostics, destination, debug_path):
        super().__init__()
        self.diagnostics = diagnostics
        self.destination = destination
        self.debug_path = debug_path
        self.error = ''

    def run(self):
        try:
            self.diagnostics.export(self.destination, self.debug_path)
        except Exception as error:
            self.error = f'{type(error).__name__}: {error}'


def _create_kill_on_close_job():
    """创建匿名 Win32 Job Object（关闭句柄即杀掉整个子进程树）。"""
    if os.name != 'nt':
        return None
    try:
        import ctypes
        import ctypes.wintypes as wt
        from .shell_worker_job import _ExtendedLimits

        kernel = ctypes.WinDLL('kernel32', use_last_error=True)
        kernel.CreateJobObjectW.argtypes = [ctypes.c_void_p, wt.LPCWSTR]
        kernel.CreateJobObjectW.restype = wt.HANDLE
        kernel.SetInformationJobObject.argtypes = [wt.HANDLE, ctypes.c_int, ctypes.c_void_p, wt.DWORD]
        kernel.SetInformationJobObject.restype = wt.BOOL
        kernel.CloseHandle.argtypes = [wt.HANDLE]
        kernel.CloseHandle.restype = wt.BOOL

        handle = kernel.CreateJobObjectW(None, None)
        if not handle:
            return None
        limits = _ExtendedLimits()
        limits.basic.flags = 0x2000  # JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
        if not kernel.SetInformationJobObject(handle, 9, ctypes.byref(limits), ctypes.sizeof(limits)):
            kernel.CloseHandle(handle)
            return None
        return handle
    except Exception:
        return None


def _assign_process_to_job(job_handle, pid):
    if not job_handle or not pid or os.name != 'nt':
        return False
    try:
        import ctypes
        import ctypes.wintypes as wt
        kernel = ctypes.WinDLL('kernel32', use_last_error=True)
        kernel.OpenProcess.argtypes = [wt.DWORD, wt.BOOL, wt.DWORD]
        kernel.OpenProcess.restype = wt.HANDLE
        kernel.AssignProcessToJobObject.argtypes = [wt.HANDLE, wt.HANDLE]
        kernel.AssignProcessToJobObject.restype = wt.BOOL
        kernel.CloseHandle.argtypes = [wt.HANDLE]
        kernel.CloseHandle.restype = wt.BOOL
        # PROCESS_SET_QUOTA (0x0100) | PROCESS_TERMINATE (0x0001)
        proc_handle = kernel.OpenProcess(0x0101, False, int(pid))
        if not proc_handle:
            return False
        try:
            return bool(kernel.AssignProcessToJobObject(job_handle, proc_handle))
        finally:
            kernel.CloseHandle(proc_handle)
    except Exception:
        return False


def _terminate_job_and_close(job_handle, proc=None):
    if os.name == 'nt' and job_handle:
        try:
            import ctypes
            import ctypes.wintypes as wt
            kernel = ctypes.WinDLL('kernel32', use_last_error=True)
            kernel.TerminateJobObject.argtypes = [wt.HANDLE, wt.UINT]
            kernel.TerminateJobObject.restype = wt.BOOL
            kernel.CloseHandle.argtypes = [wt.HANDLE]
            kernel.CloseHandle.restype = wt.BOOL
            kernel.TerminateJobObject(job_handle, 1)
            kernel.CloseHandle(job_handle)
        except Exception:
            pass
    if proc is not None and proc.poll() is None:
        try:
            proc.kill()
        except Exception:
            pass
        try:
            proc.wait(timeout=0.5)
        except Exception:
            pass


def _close_job_handle(job_handle):
    if os.name == 'nt' and job_handle:
        try:
            import ctypes
            import ctypes.wintypes as wt
            kernel = ctypes.WinDLL('kernel32', use_last_error=True)
            kernel.CloseHandle.argtypes = [wt.HANDLE]
            kernel.CloseHandle.restype = wt.BOOL
            kernel.CloseHandle(job_handle)
        except Exception:
            pass


def _git_status_env():
    env = dict(os.environ)
    env['GIT_TERMINAL_PROMPT'] = '0'
    env['GCM_INTERACTIVE'] = 'Never'
    env['GIT_OPTIONAL_LOCKS'] = '0'
    # 避免只读状态探测拉起或附着常驻的 git-fsmonitor--daemon 进程
    if 'GIT_CONFIG_COUNT' not in env:
        env['GIT_CONFIG_COUNT'] = '1'
        env['GIT_CONFIG_KEY_0'] = 'core.fsmonitor'
        env['GIT_CONFIG_VALUE_0'] = 'false'
    return env


def _run_git_status_command(cmd, cwd, timeout_sec=4.0, is_cancelled=None):
    """在独立 Job Object 中执行只读 git status；超时或取消时终止整棵进程树。"""
    job_handle = _create_kill_on_close_job()
    proc = None
    try:
        proc = subprocess.Popen(
            cmd,
            cwd=cwd,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding='utf-8',
            errors='replace',
            env=_git_status_env(),
            creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0x08000000),
        )
        if job_handle:
            _assign_process_to_job(job_handle, getattr(proc, 'pid', None))
        deadline = time.monotonic() + float(timeout_sec)
        while True:
            if is_cancelled is not None and is_cancelled():
                _terminate_job_and_close(job_handle, proc)
                job_handle = None
                return None, False, True
            remain = deadline - time.monotonic()
            if remain <= 0:
                _terminate_job_and_close(job_handle, proc)
                job_handle = None
                raise subprocess.TimeoutExpired(cmd, timeout_sec)
            slice_sec = min(0.25, remain)
            try:
                stdout, _stderr = proc.communicate(timeout=slice_sec)
                return subprocess.CompletedProcess(cmd, proc.returncode, stdout, _stderr), False, False
            except subprocess.TimeoutExpired:
                continue
    except subprocess.TimeoutExpired:
        _terminate_job_and_close(job_handle, proc)
        job_handle = None
        return None, True, False
    finally:
        _close_job_handle(job_handle)


class GitStatusWorker(QThread):
    """后台线程获取 Git 状态，避免阻塞 UI"""
    completed = pyqtSignal(str, str, object)  # dir_path, repo_root, summary_or_None

    def __init__(self, dir_path, repo_root, git_exe, parent=None):
        super().__init__(parent)
        self.dir_path = dir_path
        self.repo_root = repo_root
        self.git_exe = git_exe
        self.branch = ''
        self.timed_out = False
        self.cancelled = False

    def run(self):
        try:
            # 仅读状态，不写回索引触发 TortoiseGit 等文件监听器。
            cmd = [self.git_exe, '--no-optional-locks', 'status', '--porcelain=v1', '-b', '--untracked-files=normal']
            result, timed_out, cancelled = _run_git_status_command(
                cmd, self.repo_root, timeout_sec=4.0, is_cancelled=self.isInterruptionRequested,
            )
            self.timed_out = bool(timed_out)
            self.cancelled = bool(cancelled)
            if cancelled or result is None or result.returncode != 0:
                self.completed.emit(self.dir_path, self.repo_root, None)
                return
            lines = result.stdout.strip().splitlines()
            branch = ''
            staged = 0
            modified = 0
            untracked = 0
            for line in lines:
                if line.startswith('## '):
                    branch_info = line[3:]
                    branch = branch_info.split('...')[0].split()[0] if branch_info else ''
                    self.branch = branch
                    continue
                if len(line) < 2:
                    continue
                x, y = line[0], line[1]
                if x == '?' and y == '?':
                    untracked += 1
                else:
                    if x in ('M', 'A', 'D', 'R', 'C'):
                        staged += 1
                    if y in ('M', 'D'):
                        modified += 1
            is_clean = (staged == 0 and modified == 0 and untracked == 0)
            repo_root = os.path.normpath(self.repo_root)
            repo_name = os.path.basename(repo_root) or repo_root  # 仓库在盘符根目录时显示盘符
            rows = []
            if branch:
                rows.append((tr('分支'), branch))
            if is_clean:
                rows.append((tr('状态'), tr('✔ 无更改')))
                summary = StatusTip(repo_name, rows=tuple(rows), success_rows=(tr('状态'),))
            else:
                changes = ((tr('暂存'), staged), (tr('修改'), modified))
                counts = (*changes, (tr('未跟踪'), untracked))
                rows.extend((key, str(count)) for key, count in counts)
                summary = StatusTip(
                    repo_name, rows=tuple(rows),
                    success_rows=tuple(key for key, count in counts if not count),
                    critical_rows=tuple(key for key, count in changes if count),
                    warning_rows=(tr('未跟踪'),) if untracked else ())
            self.completed.emit(self.dir_path, self.repo_root, summary)
        except Exception:
            self.completed.emit(self.dir_path, self.repo_root, None)


class FolderSizeChecker(QThread):
    """后台线程检查文件夹大小，避免阻塞UI"""
    completed = pyqtSignal(str, int, bool)  # path, file_count, is_large
    
    def __init__(self, path, parent=None):
        super().__init__(parent)
        self.path = path
        self.should_stop = False
        self._mutex = QMutex()
    
    def run(self):
        """在后台线程中计算文件夹大小"""
        if not os.path.exists(self.path) or not os.path.isdir(self.path):
            self.completed.emit(self.path, 0, False)
            return
        
        try:
            file_count = 0
            start_time = time.time()
            
            # 快速计数，不递归子文件夹
            for entry in os.scandir(self.path):
                if self.should_stop:
                    debug_print(f"[FolderSizeChecker] Stopped checking {self.path}")
                    return
                
                file_count += 1
                
                # 超过阈值或超时则提前返回
                if file_count > LARGE_FOLDER_THRESHOLD:
                    debug_print(f"[FolderSizeChecker] Large folder detected: {self.path} (>{LARGE_FOLDER_THRESHOLD} files)")
                    self.completed.emit(self.path, file_count, True)
                    return
                
                # 超时检查
                if (time.time() - start_time) * 1000 > FOLDER_CHECK_TIMEOUT:
                    debug_print(f"[FolderSizeChecker] Timeout checking {self.path}")
                    self.completed.emit(self.path, file_count, file_count > LARGE_FOLDER_THRESHOLD)
                    return
            
            is_large = file_count > LARGE_FOLDER_THRESHOLD
            debug_print(f"[FolderSizeChecker] Folder {self.path}: {file_count} files (large={is_large})")
            self.completed.emit(self.path, file_count, is_large)
            
        except Exception as e:
            debug_print(f"[FolderSizeChecker] Error checking {self.path}: {e}")
            self.completed.emit(self.path, 0, False)
    
    def stop(self):
        """停止检查"""
        self._mutex.lock()
        self.should_stop = True
        self._mutex.unlock()


def _is_reparse_entry(entry):
    """符号链接或目录联接（如“Application Data”）：统计时不跟随，避免重复计数和死循环。"""
    try:
        if entry.is_symlink():
            return True
        return bool(getattr(entry.stat(follow_symlinks=False), 'st_file_attributes', 0) & 0x400)
    except OSError:
        return True


class FolderSizeWorker(QThread):
    """递归统计所选项目的文件数、文件夹数与总字节数；不跟随链接，可随时中断。"""
    # 字节数可能超过 32 位 int，用 object 传递 Python 整数
    progress = pyqtSignal(int, object)  # files, bytes
    completed = pyqtSignal(int, int, object, list)  # files, folders, bytes, errors

    MAX_ERRORS = 20

    def __init__(self, paths, parent=None):
        super().__init__(parent)
        self.paths = list(paths)

    def run(self):
        files = folders = total = 0
        errors = []
        last_report = time.monotonic()

        def note(error):
            if len(errors) < self.MAX_ERRORS:
                errors.append(str(error))

        pending = []
        for path in self.paths:
            try:
                if os.path.isdir(path):
                    folders += 1
                    pending.append(path)
                else:
                    files += 1
                    total += os.stat(path, follow_symlinks=False).st_size
            except OSError as error:
                note(error)
        while pending:
            if self.isInterruptionRequested():
                return
            directory = pending.pop()
            try:
                with os.scandir(directory) as entries:
                    for entry in entries:
                        if self.isInterruptionRequested():
                            return
                        try:
                            if _is_reparse_entry(entry):
                                continue
                            if entry.is_dir(follow_symlinks=False):
                                folders += 1
                                pending.append(entry.path)
                            else:
                                files += 1
                                total += entry.stat(follow_symlinks=False).st_size
                        except OSError as error:
                            note(error)
            except OSError as error:
                note(error)
            now = time.monotonic()
            if now - last_report >= 0.2:
                last_report = now
                self.progress.emit(files, total)
        if not self.isInterruptionRequested():
            self.completed.emit(files, folders, total, errors)
