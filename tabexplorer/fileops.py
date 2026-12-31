"""后台文件任务、同名冲突处理与目录比较。"""

import errno
import json
import os
import queue
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import uuid

from PyQt5.QtCore import pyqtSignal, Qt, QThread, QTimer
from PyQt5.QtWidgets import (
    QDialog, QFrame, QHBoxLayout, QHeaderView, QLabel, QLineEdit, QPushButton, QStyle, QTreeWidget, QTreeWidgetItem,
    QVBoxLayout,
)

from . import theme as _theme
from .i18n import tr
from .system import format_file_size
from .widgets import show_toast
from .search import (
    _SearchCancelled, _SearchResultQueue, _SearchTask, detect_ripgrep, iter_search_entries, parse_search_exclusions,
)
from .file_task_service import FileTaskService



class FileBatchOpWorker(QThread):
    """后台执行批量复制/删除，避免系统 Shell 弹框阻塞 UI。"""
    completed = pyqtSignal(str, int, int, list)
    progress = pyqtSignal(str, int, int, str)  # op_type, done_count, total_count, current_name

    def __init__(self, op_type, src_paths, dst_dir=None, parent=None, max_workers=0, resume_state=None):
        super().__init__(parent)
        self.op_type = str(op_type or '').lower()
        self.src_paths = [p for p in (src_paths or []) if isinstance(p, str) and p]
        self.dst_dir = dst_dir
        self.max_workers = int(max_workers or 0)
        self._cancel_requested = False
        self.cancelled = False
        self.ok_count = 0
        self.fail_count = 0
        self.done_units = 0
        self.total_units = 0
        self.started_at = 0.0
        self.bytes_done = 0
        self.bytes_total = 0
        self._progress_lock = threading.Lock()
        self._last_progress_at = 0.0
        self.failed_paths = []
        self.rename_plan = {}
        self.conflict_actions = {}  # 源路径 -> 'skip' | 'rename'；未列出的冲突项按 'rename' 处理
        self.skipped_count = 0
        state = resume_state or {}
        self.copy_state = {name: dict(state.get(name, {})) for name in ('targets', 'completed')}
        self.retry_paths = []
        self._completed_sources = set()
        self.moved = []  # 成功重命名/移动的 (新路径, 原路径)，用于撤销
        self.reboot_paths = []  # 强制删除：被占用而登记为重启后删除的路径
        self.created = []  # 复制产生的顶层目标，用于撤销
        self.replaced = []  # 被替换而移入回收站的原目标 (路径, 删除时间)
        self.recycled = []  # 移入回收站的来源
        self.restore_targets = []  # 'restore'：从回收站还原的 (原路径, 删除时间)
        self.restore_after = []  # 主操作全部成功后再从回收站还原的项目（撤销“替换”时使用）
        self.started_wall = 0.0
        self.max_bytes_per_s = 0  # 限速：0 = 不限；运行中可修改
        self._throttle_lock = threading.Lock()
        self._throttle_origin = None
        self._resume_event = threading.Event()
        self._resume_event.set()
        self.paused = False
        self.paused_seconds = 0.0
        self._paused_at = None

    def request_cancel(self):
        self._cancel_requested = True
        self._resume_event.set()

    def pause(self):
        if not self.paused and not self._cancel_requested:
            self._paused_at = time.monotonic()
            self.paused = True
            self._resume_event.clear()

    def resume(self):
        if self.paused:
            self.paused_seconds += time.monotonic() - (self._paused_at or time.monotonic())
            self._paused_at = None
            self.paused = False
            with self._throttle_lock:
                self._throttle_origin = None
            self._resume_event.set()

    def active_seconds(self):
        """已运行时间，扣除暂停时长（用于计算速度）。"""
        if not self.started_at:
            return 0.0
        paused = self.paused_seconds + (time.monotonic() - self._paused_at if self._paused_at else 0.0)
        return max(0.0, time.monotonic() - self.started_at - paused)

    def _raise_if_cancelled(self):
        while not self._resume_event.is_set() and not self._cancel_requested:
            self._resume_event.wait(0.2)
        if self._cancel_requested:
            self.cancelled = True
            raise RuntimeError("FILE_OP_CANCELLED")

    def _throttle(self, count):
        """令牌式限速：所有并发线程共享同一配额；空闲后不累积突发配额。"""
        rate = self.max_bytes_per_s
        if rate <= 0:
            return
        with self._throttle_lock:
            now = time.monotonic()
            origin = self._throttle_origin
            if origin is None or origin[2] != rate or origin[0] + origin[1] / rate < now - 1.0:
                origin = self._throttle_origin = [now, 0, rate]
            origin[1] += count
            delay = origin[0] + origin[1] / rate - now
        deadline = time.monotonic() + delay
        while not self._cancel_requested:
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                break
            time.sleep(min(remaining, 0.2))

    def _block_size(self):
        rate = self.max_bytes_per_s
        return 1024 * 1024 if rate <= 0 else int(min(1024 * 1024, max(64 * 1024, rate // 4)))

    @staticmethod
    def _staging_path(target):
        parent, name = os.path.split(target)
        return os.path.join(parent, f'.tabex-replace-{uuid.uuid4().hex[:8]}-{name}')

    @staticmethod
    def _source_is_newer(source, target):
        try:
            return os.stat(source).st_mtime_ns > os.stat(target).st_mtime_ns + 2_000_000_000
        except OSError:
            return False

    def _resolve_conflict(self, source, target):
        """返回实际处理方式：'skip' | 'overwrite' | 'rename'。来源就是目标或位于目标内时不允许替换。"""
        if not os.path.lexists(target):
            return 'rename'
        action = self.conflict_actions.get(source)
        if action == 'newer':
            action = 'overwrite' if self._source_is_newer(source, target) else 'skip'
        if action == 'overwrite':
            source_real = os.path.normcase(os.path.realpath(source))
            target_real = os.path.normcase(os.path.realpath(target))
            try:
                inside = os.path.commonpath([source_real, target_real]) == target_real
            except ValueError:
                inside = False
            if inside:
                raise ValueError(tr("不能用目标自身或其子项替换目标"))
        return action if action in ('skip', 'overwrite') else 'rename'

    def _finish_replace(self, staging, target):
        """新内容已完整写入 staging：把旧目标移入回收站（可撤销），再把 staging 改名为目标。"""
        if os.path.lexists(target):
            from send2trash import send2trash
            since = time.time()
            send2trash(os.path.abspath(target))
            self.replaced.append((target, since))
        try:
            os.rename(staging, target)
        except OSError as error:
            if os.path.lexists(target) or not any(path == target for path, _ in self.replaced):
                raise
            from .undo_journal import restore_recycled
            restored, failures = restore_recycled([(target, since)])
            if restored:
                self.replaced.remove((target, since))
                raise
            raise OSError(f'{error}; ' + '; '.join(failures)) from error
        return target

    @classmethod
    def _discard_staging(cls, staging):
        try:
            if os.path.isdir(staging) and not os.path.islink(staging):
                cls._rmtree_robust(staging)
            elif os.path.lexists(staging):
                cls._retry_remove_once_cleared(os.remove, staging)
        except OSError:
            pass

    def _emit_progress(self, current_name):
        now = time.monotonic()
        with self._progress_lock:
            if now - self._last_progress_at < 0.1:
                return
            self._last_progress_at = now
        self.progress.emit(self.op_type, self.done_units, max(1, self.total_units), current_name or "")

    def _get_io_workers(self, task_count):
        if not self.max_workers and str(self.dst_dir or '').startswith('\\\\'):
            return 1
        if task_count is None:
            return max(1, min(self.max_workers or 2, 16))
        if task_count <= 1:
            return 1
        if self.max_workers > 0:
            return max(1, min(self.max_workers, task_count, 16))
        return min(2, task_count)

    @staticmethod
    def _is_reparse_path(path):
        return os.path.islink(path) or bool(getattr(os.lstat(path), 'st_file_attributes', 0) & 0x400)

    @staticmethod
    def _recreate_dir_link(source, target):
        """复制目录链接本身（而不跟随链接复制其内容）：Junction 重建为 Junction，符号链接重建为同目标的符号链接。
        这样既不会因链接成环无限递归，也不会把指向大目录的链接意外展开复制。"""
        if os.path.lexists(target):
            raise FileExistsError(target)
        link_target = os.readlink(source)
        if link_target.startswith('\\\\?\\'):
            link_target = link_target[4:]
        if os.path.islink(source):
            os.symlink(link_target, target, target_is_directory=True)
            return
        import _winapi
        absolute = link_target if os.path.isabs(link_target) else os.path.join(os.path.dirname(source), link_target)
        _winapi.CreateJunction(os.path.normpath(absolute), target)


    @staticmethod
    def _make_unique_path(target_path):
        """避免覆盖：若目标已存在，自动追加 " - copy" 后缀。"""
        if not os.path.exists(target_path):
            return target_path
        base, ext = os.path.splitext(target_path)
        index = 1
        while True:
            suffix = " - copy" if index == 1 else f" - copy{index}"
            candidate = f"{base}{suffix}{ext}"
            if not os.path.exists(candidate):
                return candidate
            index += 1

    @staticmethod
    def _clear_readonly(path):
        """Windows 下清除只读位，避免 rmtree 删除 .git 等只读文件失败。"""
        try:
            if os.name != 'nt' or not path:
                return

            # 优先纯 Python 方式改权限，避免在 windowed exe 中频繁拉起控制台进程。
            import stat
            try:
                mode = os.stat(path).st_mode
                os.chmod(path, mode | stat.S_IWRITE)
                return
            except Exception:
                pass

            # 兜底：仅在 chmod 失败时调用 attrib，并强制无窗口。
            try:
                subprocess.run(
                    ["attrib", "-R", path],
                    check=False,
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0x08000000),
                )
            except Exception:
                pass
        except Exception:
            pass

    @classmethod
    def _retry_remove_once_cleared(cls, func, target, retries=6):
        """清只读后重试删除，覆盖 Windows 上短暂占用/权限刷新延迟场景。"""
        # 先直接删，常见场景下可避免无意义的权限修复与额外系统调用。
        try:
            func(target)
            return
        except Exception as ex:
            last_error = ex

        for attempt in range(retries):
            cls._clear_readonly(target)
            try:
                func(target)
                return
            except Exception as ex:
                last_error = ex
                time.sleep(0.05 * (attempt + 1))
        if last_error:
            raise last_error

    @classmethod
    def _rmtree_robust(cls, path):
        """递归删除目录，遇到只读文件自动修复后重试。"""
        import shutil

        def _onerror(func, target, exc_info):
            cls._retry_remove_once_cleared(func, target)

        shutil.rmtree(path, onerror=_onerror)

    def _move_path(self, source, target):
        """移动或重命名单个文件/目录；跨盘时先完整复制，全部成功后才删除来源。"""
        same_entry = os.path.normcase(os.path.abspath(target)) == os.path.normcase(os.path.abspath(source))
        if os.path.lexists(target) and not same_entry:
            raise FileExistsError(target)
        try:
            os.rename(source, target)
            return
        except OSError as error:
            # ERROR_NOT_SAME_DEVICE(17)：跨盘不能直接重命名
            if getattr(error, 'winerror', None) != 17 and error.errno != errno.EXDEV:
                raise
        if os.path.isdir(source):
            if self._is_reparse_path(source):
                self._recreate_dir_link(source, target)
                os.rmdir(source)
                return
            errors = self._copy_dir_cancelable(source, target)
            self._raise_if_cancelled()
            if errors:
                raise RuntimeError("; ".join(errors[:5]))
            self._rmtree_robust(source)
        else:
            self.bytes_total += os.path.getsize(source)
            self._copy_file_task(source, target)
            self._retry_remove_once_cleared(os.remove, source)

    def _collect_delete_tasks(self, src_dir):
        """收集目录删除任务：文件可并发删除，目录按深度逆序删除；遍历过程中可取消。"""
        file_tasks = []
        dirs_to_remove = []
        def fail_walk(error):
            raise error

        for root, dirs, files in os.walk(src_dir, topdown=True, followlinks=False, onerror=fail_walk):
            self._raise_if_cancelled()
            for name in dirs + files:
                path = os.path.join(root, name)
                if self._is_reparse_path(path):
                    raise ValueError(tr("永久删除拒绝包含链接的目录: ") + path)
            for fname in files:
                fpath = os.path.join(root, fname)
                file_tasks.append((fpath, fname))
            for dname in dirs:
                dpath = os.path.join(root, dname)
                dirs_to_remove.append((dpath, dname))
        dirs_to_remove.sort(key=lambda entry: entry[0].count(os.sep), reverse=True)
        dirs_to_remove.append((src_dir, os.path.basename(src_dir.rstrip('\\/')) or src_dir))
        return file_tasks, dirs_to_remove

    def _copy_file_task(self, src_file, dst_file):
        self._raise_if_cancelled()
        import tempfile
        def identity(path):
            info = os.stat(path)
            return info.st_dev, info.st_ino, info.st_size, info.st_mtime_ns

        source_identity = identity(src_file)
        with self._progress_lock:
            completed = self.copy_state['completed'].get(src_file)
        if completed is not None and os.path.lexists(dst_file):
            target, previous_source, previous_target = completed
            if target != dst_file or source_identity != previous_source or identity(dst_file) != previous_target:
                raise FileExistsError(tr("续作目标或来源已变化: ") + dst_file)
            with self._progress_lock:
                self.bytes_done += source_identity[2]
            return
        parent = os.path.dirname(dst_file)
        if parent:
            os.makedirs(parent, exist_ok=True)
        descriptor, temporary = tempfile.mkstemp(prefix='.tabex-copy-', dir=parent or '.')
        try:
            with os.fdopen(descriptor, 'wb') as target, open(src_file, 'rb') as source:
                while True:
                    self._raise_if_cancelled()
                    block = source.read(self._block_size())
                    if not block:
                        break
                    target.write(block)
                    with self._progress_lock:
                        self.bytes_done += len(block)
                    self._emit_progress(os.path.basename(src_file))
                    self._throttle(len(block))
            self._raise_if_cancelled()
            if identity(src_file) != source_identity:
                raise OSError(tr("复制过程中来源已变化: ") + src_file)
            shutil.copystat(src_file, temporary)
            if os.path.lexists(dst_file):
                raise FileExistsError(dst_file)
            os.rename(temporary, dst_file)
            with self._progress_lock:
                self.copy_state['completed'][src_file] = (dst_file, source_identity, identity(dst_file))
        finally:
            if os.path.exists(temporary):
                os.remove(temporary)

    def _delete_file_task(self, src_file):
        self._raise_if_cancelled()
        self._retry_remove_once_cleared(os.remove, src_file)

    def _recycle_with_shell_progress(self, path):
        with tempfile.TemporaryDirectory(prefix='tabex-recycle-') as directory:
            request = os.path.join(directory, 'request.json')
            result_path = os.path.join(directory, 'result.json')
            with open(request, 'w', encoding='utf-8') as target:
                json.dump({'path': os.path.abspath(path)}, target, ensure_ascii=True)
            if getattr(sys, 'frozen', False):
                command = [sys.executable]
            else:
                command = [sys.executable, os.path.join(os.path.dirname(os.path.dirname(__file__)), 'TabEx.py')]
            command.extend(['--shell-recycle-worker', request, result_path])
            process = subprocess.run(command, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
                                     stderr=subprocess.PIPE, creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
            try:
                with open(result_path, encoding='utf-8') as source:
                    result = json.load(source)
            except (OSError, ValueError) as error:
                raise RuntimeError(f"Recycle worker failed (exit {process.returncode}): {error}") from error
            if process.returncode:
                raise RuntimeError(result.get('error') or f"Recycle worker failed (exit {process.returncode})")
            if result.get('status') == 'cancelled':
                self.cancelled = True
                raise RuntimeError('FILE_OP_CANCELLED')
            if result.get('status') != 'completed':
                raise RuntimeError(result.get('error') or f"Recycle worker failed (exit {process.returncode})")

    def _run_parallel_file_tasks(self, tasks, task_runner, task_name_getter):
        """并发执行文件级任务，按完成顺序回传逐项进度。"""
        if not tasks:
            return []

        errors = []
        max_workers = self._get_io_workers(len(tasks) if hasattr(tasks, '__len__') else None)
        if max_workers <= 1:
            for task in tasks:
                self._raise_if_cancelled()
                name = task_name_getter(task)
                try:
                    task_runner(task)
                    self.done_units += 1
                    self._emit_progress(name)
                except RuntimeError as e:
                    if str(e) == "FILE_OP_CANCELLED":
                        self.cancelled = True
                        break
                    errors.append(f"{name}: {e}")
                    self.done_units += 1
                    self._emit_progress(name)
                except Exception as e:
                    errors.append(f"{name}: {e}")
                    self.done_units += 1
                    self._emit_progress(name)
            return errors

        from concurrent.futures import ThreadPoolExecutor, wait, FIRST_COMPLETED
        future_to_task = {}
        with ThreadPoolExecutor(max_workers=max_workers, thread_name_prefix='file-op') as executor:
            task_iter = iter(tasks)
            exhausted = False
            while future_to_task or not exhausted:
                if self._cancel_requested:
                    self.cancelled = True
                    for pending in future_to_task:
                        pending.cancel()
                    break
                while not exhausted and len(future_to_task) < max_workers * 2:
                    task = next(task_iter, None)
                    if task is None:
                        exhausted = True
                        break
                    future_to_task[executor.submit(task_runner, task)] = task
                if not future_to_task:
                    continue
                ready, _pending = wait(future_to_task, timeout=0.1, return_when=FIRST_COMPLETED)
                for future in ready:
                    task = future_to_task.pop(future)
                    name = task_name_getter(task)
                    try:
                        future.result()
                    except RuntimeError as error:
                        if str(error) == 'FILE_OP_CANCELLED':
                            self.cancelled = True
                        else:
                            errors.append(f"{name}: {error}")
                    except Exception as error:
                        errors.append(f"{name}: {error}")
                    self.done_units += 1
                    self._emit_progress(name)

        return errors

    def _copy_dir_cancelable(self, src_dir, dst_dir):
        def fail_walk(error):
            raise error

        def tasks():
            for root, dirs, files in os.walk(src_dir, followlinks=False, onerror=fail_walk):
                self._raise_if_cancelled()
                relative = os.path.relpath(root, src_dir)
                destination = dst_dir if relative == '.' else os.path.join(dst_dir, relative)
                os.makedirs(destination, exist_ok=True)
                for dirname in list(dirs):
                    candidate = os.path.join(root, dirname)
                    if self._is_reparse_path(candidate):
                        dirs.remove(dirname)
                        self._recreate_dir_link(candidate, os.path.join(destination, dirname))
                self.total_units += len(files) + len(dirs)
                self.done_units += 1
                for filename in files:
                    self._raise_if_cancelled()
                    source = os.path.join(root, filename)
                    self.bytes_total += os.path.getsize(source)
                    yield source, os.path.join(destination, filename), filename

        return self._run_parallel_file_tasks(
            tasks(),
            task_runner=lambda t: self._copy_file_task(t[0], t[1]),
            task_name_getter=lambda t: t[2]
        )

    def _delete_dir_cancelable(self, src_dir):
        file_tasks, dirs_to_remove = self._collect_delete_tasks(src_dir)
        # 根目录已按 1 个单位计入总量，这里补上目录内实际条目数，避免进度超过 100%。
        self.total_units += len(file_tasks) + len(dirs_to_remove) - 1
        delete_errors = self._run_parallel_file_tasks(
            file_tasks,
            task_runner=lambda t: self._delete_file_task(t[0]),
            task_name_getter=lambda t: t[1]
        )

        for dpath, dname in dirs_to_remove:
            self._raise_if_cancelled()
            try:
                self._retry_remove_once_cleared(os.rmdir, dpath)
            except Exception as e:
                delete_errors.append(f"{dpath}: {e}")
            self.done_units += 1
            self._emit_progress(dname)

        return delete_errors

    def _run_force_delete(self):
        """强制删除：先在本进程处理，拒绝访问/被占用的项目统一提权一次，最后报告仍占用的程序。"""
        from . import force_delete

        def done(path):
            self.done_units += 1
            self._emit_progress(os.path.basename(path.rstrip('\\/')) or path)

        result = force_delete.delete_paths(self.src_paths, cancel=lambda: self._cancel_requested,
                                           on_item_done=done)
        self._raise_if_cancelled()
        pending = result.needs_elevation()
        if pending and not force_delete.is_admin():
            elevated = force_delete.run_elevated(pending, cancel=lambda: self._cancel_requested)
            if elevated is not None:
                result.merge_json(elevated)
        errors, reboot = [], set(result.reboot)
        for path in self.src_paths:
            state = result.status.get(path)
            if state in ('deleted', 'reboot'):
                self.ok_count += 1
                self._completed_sources.add(path)
                continue
            self.fail_count += 1
            self.failed_paths.append(path)
            if state == 'protected':
                errors.append(f"{path}: " + tr("系统或驱动器根目录，已拒绝强制删除"))
                continue
            details = result.errors.get(path) or []
            in_use = [sub for sub, code, _msg in details if code in force_delete.IN_USE_ERRORS]
            first = details[0] if details else (path, 0, '')
            message = f"{path}: {first[2] or first[1]}"
            if in_use:
                apps = force_delete.locking_processes(in_use)
                if apps:
                    message += ' — ' + tr("被以下程序占用：{}").format('、'.join(apps))
            errors.append(message)
        self.reboot_paths = sorted(reboot)
        return errors

    def run(self):
        import shutil

        self.started_at = time.monotonic()
        self.started_wall = time.time()
        self.ok_count = 0
        self.fail_count = 0
        errors = []
        self.total_units = max(1, len(self.src_paths))
        self.done_units = 0

        self._emit_progress("")
        undo_started = time.time()

        try:
            self._raise_if_cancelled()
            guard = getattr(self, 'undo_guard', None)
            if guard is not None:
                from .undo_journal import plan_undo
                entry, action, payload = guard
                if plan_undo(entry) != (action, payload, []):
                    raise ValueError(tr('文件已被改动：{}').format(entry.label()))
            if self.op_type == 'copy':
                if not self.dst_dir or not os.path.isdir(self.dst_dir):
                    self.failed_paths = list(self.src_paths)
                    self.retry_paths = list(self.src_paths)
                    self.completed.emit(self.op_type, 0, len(self.src_paths), [tr("复制失败：目标目录无效")])
                    return

                for src in self.src_paths:
                    try:
                        self._raise_if_cancelled()
                        src_norm = os.path.normpath(src)
                        name = os.path.basename(src_norm) or os.path.basename(os.path.dirname(src_norm)) or 'item'
                        target = os.path.join(self.dst_dir, name)
                        previous_target = self.copy_state['targets'].get(src)
                        staging = None
                        action = 'rename' if previous_target else self._resolve_conflict(src_norm, target)
                        if action == 'skip':
                            self.skipped_count += 1
                            self._completed_sources.add(src)
                            self.done_units += 1
                            self._emit_progress(name)
                            continue
                        if previous_target:
                            dst_path, target_real = previous_target
                            if os.path.normcase(os.path.realpath(dst_path)) != target_real:
                                raise ValueError(tr("续作目标路径已变化: ") + dst_path)
                        elif action == 'overwrite':
                            dst_path = staging = self._staging_path(target)
                        else:
                            dst_path = self._make_unique_path(target)
                            self.copy_state['targets'][src] = (dst_path, os.path.normcase(os.path.realpath(dst_path)))
                        try:
                            if os.path.isdir(src_norm):
                                if self._is_reparse_path(src_norm):
                                    self._recreate_dir_link(src_norm, dst_path)
                                else:
                                    source_real = os.path.normcase(os.path.realpath(src_norm))
                                    target_real = os.path.normcase(os.path.realpath(dst_path))
                                    try:
                                        nested = os.path.commonpath([source_real, target_real]) == source_real
                                    except ValueError:
                                        nested = False
                                    if nested:
                                        raise ValueError(tr("不能将目录复制到自身或其子目录"))
                                    dir_errors = self._copy_dir_cancelable(src_norm, dst_path)
                                    self._raise_if_cancelled()
                                    if dir_errors:
                                        raise RuntimeError("; ".join(dir_errors[:5]))
                            else:
                                self.bytes_total += os.path.getsize(src_norm)
                                self._copy_file_task(src_norm, dst_path)
                            if staging:
                                dst_path = self._finish_replace(staging, target)
                                staging = None
                        finally:
                            if staging:
                                self._discard_staging(staging)
                        if not os.path.isdir(src_norm) or self._is_reparse_path(src_norm):
                            self.done_units += 1
                            self._emit_progress(name)
                        self.created.append(dst_path)
                        self.ok_count += 1
                        self._completed_sources.add(src)
                    except RuntimeError as e:
                        if str(e) == "FILE_OP_CANCELLED":
                            break
                        self.fail_count += 1
                        self.failed_paths.append(src)
                        errors.append(f"{src}: {e}")
                    except Exception as e:
                        self.fail_count += 1
                        self.failed_paths.append(src)
                        errors.append(f"{src}: {e}")

            elif self.op_type == 'move':
                if not self.dst_dir or not os.path.isdir(self.dst_dir):
                    self.failed_paths = list(self.src_paths)
                    self.retry_paths = list(self.src_paths)
                    self.completed.emit(self.op_type, 0, len(self.src_paths), [tr("移动失败：目标目录无效")])
                    return
                for src in self.src_paths:
                    try:
                        self._raise_if_cancelled()
                        src_norm = os.path.normpath(src)
                        name = os.path.basename(src_norm) or 'item'
                        target = os.path.join(self.dst_dir, name)
                        if os.path.normcase(os.path.dirname(src_norm)) == os.path.normcase(os.path.normpath(self.dst_dir)):
                            raise ValueError(tr("来源已在目标目录中"))
                        action = self._resolve_conflict(src_norm, target)
                        if action == 'skip':
                            self.skipped_count += 1
                            self._completed_sources.add(src)
                            self.done_units += 1
                            self._emit_progress(name)
                            continue
                        staging = None
                        if action == 'overwrite':
                            dst_path = staging = self._staging_path(target)
                        else:
                            dst_path = self._make_unique_path(target)
                        if os.path.isdir(src_norm):
                            source_real = os.path.normcase(os.path.realpath(src_norm))
                            target_real = os.path.normcase(os.path.realpath(dst_path))
                            try:
                                nested = os.path.commonpath([source_real, target_real]) == source_real
                            except ValueError:
                                nested = False
                            if nested:
                                raise ValueError(tr("不能将目录移动到自身或其子目录"))
                        self._move_path(src_norm, dst_path)
                        if staging:
                            try:
                                dst_path = self._finish_replace(staging, target)
                            except Exception:
                                # 无法替换旧目标：把来源移回原处，保持移动前的状态
                                try:
                                    self._move_path(staging, src_norm)
                                except Exception as rollback_error:
                                    raise OSError(tr("替换失败，来源暂存在 {}：{}").format(staging, rollback_error))
                                raise
                        self.moved.append((dst_path, src_norm))
                        self.done_units += 1
                        self._emit_progress(name)
                        self.ok_count += 1
                        self._completed_sources.add(src)
                    except RuntimeError as e:
                        if str(e) == "FILE_OP_CANCELLED":
                            break
                        self.fail_count += 1
                        self.failed_paths.append(src)
                        errors.append(f"{src}: {e}")
                    except Exception as e:
                        self.fail_count += 1
                        self.failed_paths.append(src)
                        errors.append(f"{src}: {e}")

            elif self.op_type in ('delete', 'shell_delete', 'permanent_delete'):
                for src in self.src_paths:
                    try:
                        self._raise_if_cancelled()
                        src_norm = os.path.normpath(src)
                        name = os.path.basename(src_norm.rstrip('\\/')) or src_norm
                        if self.op_type == 'delete':
                            from send2trash import send2trash
                            since = time.time()
                            send2trash(os.path.abspath(src_norm))
                            self.recycled.append((src_norm, since))
                            self.done_units += 1
                            self._emit_progress(name)
                        elif self.op_type == 'shell_delete':
                            since = time.time()
                            self._recycle_with_shell_progress(src_norm)
                            if not os.path.lexists(src_norm):
                                self.recycled.append((src_norm, since))
                            self.done_units += 1
                            self._emit_progress(name)
                        elif os.path.isdir(src_norm):
                            if self._is_reparse_path(src_norm):
                                raise ValueError(tr("永久删除拒绝目录链接: ") + src_norm)
                            dir_errors = self._delete_dir_cancelable(src_norm)
                            self._raise_if_cancelled()
                            if dir_errors:
                                raise RuntimeError("; ".join(dir_errors[:5]))
                        else:
                            self._retry_remove_once_cleared(os.remove, src_norm)
                            self.done_units += 1
                            self._emit_progress(name)
                        self.ok_count += 1
                        self._completed_sources.add(src)
                    except RuntimeError as e:
                        if str(e) == "FILE_OP_CANCELLED":
                            break
                        self.fail_count += 1
                        self.failed_paths.append(src)
                        errors.append(f"{src}: {e}")
                    except Exception as e:
                        self.fail_count += 1
                        self.failed_paths.append(src)
                        errors.append(f"{src}: {e}")
            elif self.op_type == 'force_delete':
                errors.extend(self._run_force_delete())
            elif self.op_type == 'restore':
                from .undo_journal import restore_recycled
                for original, since in self.restore_targets:
                    self._raise_if_cancelled()
                    guard = getattr(self, 'undo_guard', None)
                    before = guard[0].restore_before if guard else None
                    restored, restore_errors = (restore_recycled([(original, since)], before=before)
                                                if before is not None else restore_recycled([(original, since)]))
                    if restored:
                        self.ok_count += 1
                        self._completed_sources.add(original)
                    else:
                        self.fail_count += 1
                        self.failed_paths.append(original)
                        errors.extend(restore_errors)
                    self.done_units += 1
                    self._emit_progress(os.path.basename(original))
            elif self.op_type == 'rename':
                destinations = set()
                for source in self.src_paths:
                    self._raise_if_cancelled()
                    target = self.rename_plan[source]
                    normalized = os.path.normcase(os.path.abspath(target))
                    # 仅改大小写时目标在 Windows 上与来源是同一项，不算冲突
                    case_only = normalized == os.path.normcase(os.path.abspath(source))
                    if normalized in destinations or (os.path.lexists(target) and not case_only):
                        raise FileExistsError(target)
                    if not os.path.lexists(source):
                        raise FileNotFoundError(source)
                    destinations.add(normalized)
                for source in self.src_paths:
                    self._raise_if_cancelled()
                    try:
                        self._move_path(source, self.rename_plan[source])
                        self.moved.append((self.rename_plan[source], source))
                        self.ok_count += 1
                        self._completed_sources.add(source)
                    except RuntimeError as error:
                        if str(error) == "FILE_OP_CANCELLED":
                            raise
                        self.fail_count += 1
                        self.failed_paths.append(source)
                        errors.append(f"{source}: {error}")
                    except (OSError, ValueError) as error:
                        self.fail_count += 1
                        self.failed_paths.append(source)
                        errors.append(f"{source}: {error}")
                    self.done_units += 1
                    self._emit_progress(os.path.basename(source))
            else:
                self.fail_count = len(self.src_paths)
                errors.append(tr("不支持的操作类型"))
        except Exception as e:
            if str(e) == 'FILE_OP_CANCELLED':
                self.cancelled = True
            else:
                self.fail_count = max(self.fail_count, len(self.src_paths) - self.ok_count)
                self.failed_paths = list(self.src_paths) if not self.ok_count else self.failed_paths
                errors.append(str(e))

        if self.restore_after and self.op_type == 'delete' and getattr(self, 'undo_guard', None):
            entry = self.undo_guard[0]
            entry.restore_before = entry.restore_before or undo_started
        if self.restore_after and not self.cancelled and not self.fail_count and not errors:
            from .undo_journal import restore_recycled
            if self.op_type == 'delete' and getattr(self, 'undo_guard', None):
                self.restored_after, restore_errors = restore_recycled(self.restore_after, before=self.undo_guard[0].restore_before)
            else:
                self.restored_after, restore_errors = restore_recycled(self.restore_after)
            errors.extend(restore_errors)

        if self.cancelled and self.done_units < self.total_units:
            errors.append(tr("回收操作已取消或未完成，请检查系统提示") if self.op_type == 'shell_delete'
                          else tr("操作已取消"))

        self.retry_paths = [source for source in self.src_paths if source not in self._completed_sources]
        if not self.retry_paths:
            self.copy_state['completed'].clear()
        self.completed.emit(self.op_type, self.ok_count, self.fail_count, errors)


class FileTaskPanel(QDialog):
    tasks_changed = pyqtSignal()

    def __init__(self, parent, service=None):
        super().__init__(parent)
        self._owner = parent
        self.setWindowTitle(tr("文件任务"))
        self.resize(960, 420)
        if '_theme' in globals():
            _theme.bind_style(self, _theme.DIALOG_CSS)
        self.service = service if service is not None else FileTaskService(worker_factory=FileBatchOpWorker)
        self.journal = self.service.journal
        self._rows = {}
        self._row_controls = {}
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(10)
        self.table = QTreeWidget(self)
        self.table.setHeaderLabels([tr("操作"), tr("目标 / 来源"), tr("状态"), tr("进度")])
        self.table.setRootIsDecorated(False)
        self.table.setSelectionMode(QTreeWidget.SingleSelection)
        self.table.setAlternatingRowColors(True)
        self.table.setUniformRowHeights(True)
        self.table.setTextElideMode(Qt.ElideMiddle)
        from PyQt5.QtWidgets import QHeaderView, QStyle
        self.table.header().setStretchLastSection(False)
        self.table.header().setSectionResizeMode(1, QHeaderView.Stretch)
        self.table.header().setSectionResizeMode(2, QHeaderView.Stretch)
        for column in (0, 3):
            self.table.header().setSectionResizeMode(column, QHeaderView.ResizeToContents)
        self.table.setStyleSheet(f'QTreeView::item {{ height: {max(40, self.fontMetrics().height() * 2 + 8)}px; }}')
        self.table.itemDoubleClicked.connect(lambda *_args: self.open_selected_location())
        self.table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self._show_context_menu)
        layout.addWidget(self.table, 1)
        self.empty_label = QLabel(tr("暂无文件任务。后台复制、移动、删除和重命名会显示在这里。"), self.table.viewport())
        self.empty_label.setObjectName('tabexMutedLabel')
        self.empty_label.setAlignment(Qt.AlignCenter)
        self.empty_label.setWordWrap(True)
        controls = QHBoxLayout()
        controls.setSpacing(8)
        for name, label, icon, callback in (
                ('pause_button', '暂停', QStyle.SP_MediaPause, self.toggle_pause_selected),
                ('cancel_button', '取消任务', QStyle.SP_BrowserStop, self.cancel_selected),
                ('retry_button', '重试失败项', QStyle.SP_BrowserReload, self.retry_selected),
                ('errors_button', '查看错误', QStyle.SP_MessageBoxWarning, self.show_errors),
                ('open_button', '打开位置', QStyle.SP_DirOpenIcon, self.open_selected_location),
                ('clear_button', '清除已完成', QStyle.SP_DialogResetButton, self.clear_completed)):
            button = QPushButton(tr(label), self)
            button.setIcon(self.style().standardIcon(icon))
            button.setToolTip(tr(label))
            button.setMinimumHeight(30)
            button.setAutoDefault(False)
            if name == 'cancel_button':
                button.setObjectName('tabexDangerBtn')
            button.clicked.connect(callback)
            setattr(self, name, button)
            if name in ('retry_button', 'errors_button'):
                button.hide()
            else:
                controls.addWidget(button)
        controls.addStretch(1)
        from PyQt5.QtWidgets import QComboBox
        speed_label = QLabel(tr("限速"), self)
        speed_label.setObjectName('tabexMutedLabel')
        controls.addWidget(speed_label)
        self.speed_combo = QComboBox(self)
        for text, value in ((tr("不限"), 0), ('1 MB/s', 1 << 20), ('5 MB/s', 5 << 20), ('10 MB/s', 10 << 20),
                            ('20 MB/s', 20 << 20), ('50 MB/s', 50 << 20), ('100 MB/s', 100 << 20)):
            self.speed_combo.addItem(text, value)
        self.speed_combo.setToolTip(tr("限制所有复制/移动任务的总写入速度，立即生效"))
        self.speed_combo.currentIndexChanged.connect(lambda _index: self.set_speed_limit(self.speed_combo.currentData()))
        controls.addWidget(self.speed_combo)
        layout.addLayout(controls)
        self.timer = QTimer(self)
        self.timer.setInterval(250)
        self.timer.timeout.connect(self.refresh_progress)
        self.table.currentItemChanged.connect(self._update_controls)
        from PyQt5.QtWidgets import QShortcut
        from PyQt5.QtGui import QKeySequence
        QShortcut(QKeySequence(Qt.Key_Space), self.table, activated=self.toggle_pause_selected)
        QShortcut(QKeySequence(Qt.Key_Delete), self.table, activated=self.cancel_selected)
        QShortcut(QKeySequence(Qt.Key_Return), self.table, activated=self.open_selected_location)
        self.service.changed.connect(self._sync_records)
        if service is None:
            self.service.finished.connect(self._notify_task_result)
        self._sync_records()

    @property
    def records(self):
        return self.service.records

    def row_for(self, record):
        return self._rows.get(record['id'])

    def _add_row_controls(self, record, row):
        from PyQt5.QtWidgets import QProgressBar, QWidget
        widget = QWidget(self.table)
        layout = QHBoxLayout(widget)
        layout.setContentsMargins(4, 2, 4, 2)
        layout.setSpacing(4)
        progress = QProgressBar(widget)
        progress.setRange(0, 100)
        progress.setMinimumWidth(self.fontMetrics().horizontalAdvance('100%') + 24)
        progress.setAccessibleName(tr('进度'))
        layout.addWidget(progress)
        for name, text, callback in (('details', '查看错误', self._show_record_errors),
                                      ('retry', '重试失败项', self._retry_record)):
            button = QPushButton(tr(text), widget)
            button.setAutoDefault(False)
            button.clicked.connect(lambda _checked=False, run=callback: run(record))
            layout.addWidget(button)
            button.hide()
        progress.hide()
        self._row_controls[record['id']] = (widget, progress, layout.itemAt(1).widget(), layout.itemAt(2).widget())
        self.table.setItemWidget(row, 3, widget)

    def _sync_records(self):
        self._sync_speed_limit()
        active = {record['id'] for record in self.records}
        for key in self._rows.keys() - active:
            row = self._rows.pop(key)
            self._row_controls.pop(key)
            self.table.takeTopLevelItem(self.table.indexOfTopLevelItem(row))
        for record in self.records:
            row = self.row_for(record)
            if row is None:
                op = record['op']
                names = {'copy': '复制', 'move': '移动', 'delete': '回收站', 'shell_delete': '回收站',
                         'permanent_delete': '永久删除', 'force_delete': '强制删除', 'restore': '撤销', 'rename': '重命名'}
                name = '撤销' if record['undo'] else names.get(op, op)
                paths = record['paths'] + ([record['destination']] if record['destination'] else [])
                location = record['destination'] or next(iter(paths), '')
                row = QTreeWidgetItem([tr(name), location, '', ''])
                row.setData(0, Qt.UserRole, record['id'])
                row.setToolTip(1, '\n'.join(paths))
                self._rows[record['id']] = row
                self.table.addTopLevelItem(row)
                self._add_row_controls(record, row)
            widget, progress, details, retry = self._row_controls[record['id']]
            details.setVisible(bool(record['errors']))
            retry.setVisible(bool(record['done'] and record['retry_paths']))
            retry.setText(tr('继续剩余项') if record.get('cancelled') else tr('重试失败项'))
            progress.setVisible(record['started'] and not record['completed'])
            widget.setVisible(not record['completed'] or bool(record['errors'] or (record['done'] and record['retry_paths'])))
            if record['completed']:
                summary = record['summary']
                icon = {'已取消': QStyle.SP_BrowserStop, '全部成功': QStyle.SP_DialogApplyButton}.get(
                    record['result_state'], QStyle.SP_MessageBoxWarning)
                error = record['errors'][0].splitlines() if record['errors'] else []
                row.setText(2, '\n'.join([summary, *error[:1]]))
                row.setIcon(2, self.style().standardIcon(icon))
                row.setText(3, record['final_progress'])
                row.setToolTip(2, '\n'.join([summary, *record['errors']]))
            else:
                worker = record['worker']
                state = ('取消中' if worker._cancel_requested else '已暂停' if worker.paused
                         else '运行中' if record['started'] else '排队中')
                row.setText(2, tr(state))
        if self.table.currentItem() is None and self.table.topLevelItemCount():
            self.table.setCurrentItem(self.table.topLevelItem(0))
        if self.service.has_running_tasks():
            if not self.timer.isActive():
                self.timer.start()
            self.refresh_progress()
        else:
            self.timer.stop()
        self._update_controls()
        self.tasks_changed.emit()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.empty_label.setGeometry(self.table.viewport().rect().adjusted(24, 0, -24, 0))

    def _show_context_menu(self, position):
        from PyQt5.QtWidgets import QApplication, QMenu
        item = self.table.itemAt(position)
        if item is not None:
            self.table.setCurrentItem(item)
        record = self.selected_record()
        menu = QMenu(self)
        if '_theme' in globals():
            _theme.apply_menu_style(menu)
        for button in (self.pause_button, self.cancel_button, self.retry_button, self.errors_button,
                       self.open_button):
            action = menu.addAction(button.icon(), button.text(), button.click)
            action.setEnabled(button.isEnabled())
        if record:
            menu.addSeparator()
            paths = '\n'.join(record['paths'] + ([record['destination']] if record['destination'] else []))
            menu.addAction(tr("复制路径"), lambda: QApplication.clipboard().setText(paths))
            owner = self._owner
            if record.get('undo_entry') and self.journal.get(record['undo_entry']) is not None \
                    and hasattr(owner, 'undo_last_file_operation'):
                menu.addAction(tr("撤销"), lambda entry=record['undo_entry']: owner.undo_last_file_operation(entry))
        menu.addSeparator()
        running = [entry for entry in self.records if entry['worker'] is not None and not entry.get('completed')]
        any_paused = any(entry['worker'].paused for entry in running)
        menu.addAction(tr("全部继续") if any_paused else tr("全部暂停"),
                       lambda: self.pause_all(not any_paused)).setEnabled(bool(running))
        menu.addAction(self.clear_button.text(), self.clear_completed).setEnabled(self.clear_button.isEnabled())
        menu.exec_(self.table.viewport().mapToGlobal(position))
        menu.deleteLater()

    def _update_controls(self, *args):
        self.empty_label.setVisible(not self.records)
        self.empty_label.setGeometry(self.table.viewport().rect().adjusted(24, 0, -24, 0))
        record = self.selected_record()
        worker = record['worker'] if record else None
        running = bool(worker and not record.get('completed') and not worker._cancel_requested)
        self.cancel_button.setEnabled(running)
        pausable = running and record['op'] in ('copy', 'move', 'permanent_delete', 'delete', 'rename', 'restore')
        self.pause_button.setEnabled(pausable)
        paused = bool(worker and worker.paused)
        self.pause_button.setText(tr('继续') if paused else tr('暂停'))
        self.pause_button.setIcon(self.style().standardIcon(QStyle.SP_MediaPlay if paused else QStyle.SP_MediaPause))
        self.retry_button.setEnabled(bool(record and record['done'] and record.get('retry_paths', record['failed'])))
        self.retry_button.setText(tr('继续剩余项') if record and record.get('cancelled') else tr('重试失败项'))
        self.errors_button.setEnabled(bool(record and record['errors']))
        self.open_button.setEnabled(bool(record and (record['destination'] or record['paths'])))
        self.clear_button.setEnabled(any(entry['done'] for entry in self.records))

    def open_selected_location(self):
        record = self.selected_record()
        if not record:
            return
        path = record['destination'] or (os.path.dirname(record['paths'][0]) if record['paths'] else '')
        owner = self._owner
        if path and owner is not None and hasattr(owner, 'add_new_tab'):
            owner.add_new_tab(path)

    @property
    def max_running_tasks(self):
        return self.service.max_running

    @max_running_tasks.setter
    def max_running_tasks(self, value):
        self.service.max_running = value

    def task_counts(self):
        return self.service.counts()

    def task_item_counts(self):
        return self.service.item_counts()

    def set_speed_limit(self, bytes_per_s, persist=True):
        self.service.set_speed_limit(bytes_per_s)
        limit = self.service.speed_limit
        owner = self._owner
        config = getattr(owner, 'config', None)
        if persist and isinstance(config, dict) and config.get('file_op_speed_limit') != limit:
            config['file_op_speed_limit'] = limit
            if hasattr(owner, 'save_config'):
                owner.save_config()
        self._sync_speed_limit()

    def _sync_speed_limit(self):
        index = self.speed_combo.findData(self.service.speed_limit)
        if index >= 0 and index != self.speed_combo.currentIndex():
            self.speed_combo.blockSignals(True)
            self.speed_combo.setCurrentIndex(index)
            self.speed_combo.blockSignals(False)


    def toggle_pause_selected(self):
        record = self.selected_record()
        worker = record['worker'] if record else None
        if worker is None or record.get('completed'):
            return
        self.service.pause_records([record], not worker.paused)

    def pause_all(self, paused=True):
        self.service.pause_records(self.records, paused)

    def attach_recovery_store(self, store):
        self.service.attach_recovery_store(store)

    def show_recovery_summary(self):
        from PyQt5.QtWidgets import QMessageBox
        lines = []
        for entry in reversed(list(self.service.recovery_rows.values())):
            if not isinstance(entry, dict) or entry.get('state') not in ('interrupted', 'incomplete', 'done'):
                continue
            if entry['state'] == 'interrupted':
                summary = tr('已中断：逐项结果未知，请核对来源和目标。')
            else:
                summary = str(entry.get('summary', ''))
            paths = entry.get('paths')
            if not isinstance(paths, list):
                paths = []
            details = [summary, str(entry.get('destination') or '')]
            if entry['state'] == 'interrupted':
                details.extend(map(str, paths[:8]))
            else:
                for key, label in (('completed', tr('成功')), ('remaining', tr('未完成')),
                                   ('replaced', tr('被替换的目标'))):
                    items = entry.get(key)
                    if isinstance(items, list) and items:
                        details.append(f'{label} ({len(items)})')
                        details.extend(map(str, items[:8]))
            lines.append('\n'.join(details))
        box = QMessageBox(self)
        box.setWindowTitle(tr('文件操作恢复摘要'))
        box.setText(tr('记录只供核对，不会自动重新执行文件操作。'))
        box.setDetailedText('\n\n'.join(lines) if lines else tr('没有可供核对的任务。'))
        box.exec_()
        box.deleteLater()

    def start_undo(self, entry, action, payload):
        return self.service.start_undo(entry, action, payload)

    def start_task(self, *args, **kwargs):
        worker = self.service.start_task(*args, **kwargs)
        self.select_record(self.records[-1])
        return worker

    def select_record(self, record):
        row = self.row_for(record)
        if row is not None:
            self.table.setCurrentItem(row)

    def _notify_task_result(self, record):
        if self._owner is None or self.isVisible():
            return

        def show_record():
            self.select_record(record)
            if hasattr(self._owner, 'show_file_tasks'):
                self._owner.show_file_tasks()
            else:
                self.show()
                self.raise_()

        notify_file_task_result(self._owner, record, show_record)

    def has_running_tasks(self):
        return self.service.has_running_tasks()

    def running_records(self, tab=None):
        return self.service.running_records(tab)

    def cancel_records(self, records):
        return self.service.cancel_records(records)

    def last_undoable_record(self):
        """兼容旧接口：最近一次仍可撤销的重命名/移动任务。"""
        for record in reversed(self.records):
            if record.get('completed') and record.get('moved'):
                return record
        return None

    def refresh_progress(self):
        for record in self.records:
            worker = record['worker']
            if worker is None or record['completed'] or not record['started']:
                continue
            row = self.row_for(record)
            _widget, progress, _details, _retry = self._row_controls[record['id']]
            done, total = worker.done_units, worker.total_units
            if worker.op_type in ('copy', 'move') and worker.bytes_total:
                elapsed = max(0.1, worker.active_seconds())
                speed = worker.bytes_done / elapsed
                text = f"{format_file_size(worker.bytes_done)} / {format_file_size(worker.bytes_total)}"
                if not worker.paused:
                    text += f"  {format_file_size(speed)}/s"
                    remaining = max(0, worker.bytes_total - worker.bytes_done)
                    if speed > 0 and remaining and elapsed > 1.5:
                        text += "  " + tr("剩余 {}").format(_format_duration(remaining / speed))
                done, total = worker.bytes_done, worker.bytes_total
            else:
                text = f'{done} / {total}'
            row.setText(3, text)
            progress.setRange(0, 100 if total else 0)
            if total:
                progress.setValue(max(0, min(100, int(100 * done / total))))
            progress.setToolTip(text)
            progress.setAccessibleDescription(text)

    def selected_record(self):
        row = self.table.currentItem()
        key = row.data(0, Qt.UserRole) if row is not None else None
        return next((entry for entry in self.records if entry['id'] == key), None)

    def cancel_selected(self):
        record = self.selected_record()
        if record:
            shell_delete = record['op'] == 'shell_delete' and record['started']
            if self.service.cancel_records([record]) and shell_delete:
                show_toast(self, tr("提示"), tr("请在系统删除进度窗口暂停或取消当前项目"), level="info")

    def retry_selected(self):
        self._retry_record(self.selected_record())

    def _retry_record(self, record):
        if not record or record not in self.records or not record['done']:
            return
        remaining = record.get('retry_paths', record['failed'])
        if not remaining:
            return
        from PyQt5.QtWidgets import QMessageBox
        if QMessageBox.question(self, tr("继续剩余项"), '\n'.join(remaining),
                                QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        if record in self.records and self.service.retry(record) is not None:
            self.select_record(self.records[-1])

    def show_errors(self):
        self._show_record_errors(self.selected_record())

    def _show_record_errors(self, record):
        if record and record in self.records:
            from PyQt5.QtWidgets import QMessageBox
            box = QMessageBox(self)
            box.setWindowTitle(tr("任务详情"))
            box.setText(record.get('summary', ''))
            box.setDetailedText('\n'.join(record['errors']) or tr("无错误"))
            box.exec_()
            box.deleteLater()

    def clear_completed(self):
        self.service.clear_completed()


def notify_file_task_result(owner, record, show_record):
    if record['errors'] or record['cancelled']:
        show_toast(owner, tr('文件任务'), record.get('summary', ''), level='warning',
                   action_text=tr('查看任务') if record['cancelled'] else tr('查看失败项 / 重试'), action=show_record)
    elif record.get('undo_entry') and hasattr(owner, 'undo_last_file_operation'):
        entry_id = record['undo_entry']
        show_toast(owner, tr('文件任务'), record.get('summary', ''), level='success',
                   action_text=tr('撤销'), action=lambda: owner.undo_last_file_operation(entry_id))
    else:
        path = record['destination'] or (os.path.dirname(record['paths'][0]) if record['paths'] else '')
        can_open = path and hasattr(owner, 'add_new_tab')
        show_toast(owner, tr('文件任务'), record.get('summary', ''), level='success',
                   action_text=tr('打开位置') if can_open else tr('查看任务'),
                   action=(lambda: owner.add_new_tab(path)) if can_open else show_record)


def _format_duration(seconds):
    seconds = int(seconds + 0.5)
    if seconds < 60:
        return tr("{} 秒").format(seconds)
    if seconds < 3600:
        return tr("{} 分 {} 秒").format(seconds // 60, seconds % 60)
    return tr("{} 小时 {} 分").format(seconds // 3600, seconds % 3600 // 60)


def _find_copy_conflicts(paths, dst_dir):
    """返回目标目录已有同名项的来源路径；复制到来源所在目录时按系统习惯自动重命名，不算冲突。"""
    dst_key = os.path.normcase(os.path.normpath(dst_dir))
    conflicts = []
    for source in paths:
        normalized = os.path.normpath(source)
        if os.path.normcase(os.path.dirname(normalized)) == dst_key:
            continue
        name = os.path.basename(normalized)
        if name and os.path.lexists(os.path.join(dst_dir, name)):
            conflicts.append(source)
    return conflicts


def _describe_entry(path):
    """冲突对比用的简短描述：(大小文本, 修改时间文本, 修改时间 ns)。"""
    try:
        info = os.stat(path)
    except OSError:
        return '—', '—', 0
    stamp = time.strftime('%Y-%m-%d %H:%M', time.localtime(info.st_mtime))
    if os.path.isdir(path):
        return tr("文件夹"), stamp, info.st_mtime_ns
    return format_file_size(info.st_size), stamp, info.st_mtime_ns


CONFLICT_CHOICES = (
    ('overwrite', '替换'),
    ('skip', '跳过'),
    ('rename', '保留两者'),
    ('newer', '较新者替换'),
)


class CopyConflictDialog(QDialog):
    """同名冲突处理：逐项对比来源与目标的大小和修改时间，选择替换 / 跳过 / 保留两者 / 仅较新者替换。

    替换时旧目标先移入回收站，可以通过“撤销”恢复。"""

    def __init__(self, conflicts, dst_dir, parent=None, operation='copy'):
        super().__init__(parent)
        from PyQt5.QtWidgets import QComboBox, QDialogButtonBox
        self.setWindowTitle(tr("替换或跳过文件"))
        self.resize(820, 460)
        if '_theme' in globals():
            _theme.bind_style(self, _theme.DIALOG_CSS)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 16, 18, 16)
        layout.setSpacing(12)
        verb = tr("移动") if operation == 'move' else tr("复制")
        title = QLabel(tr("目标位置已有 {} 个同名项目").format(len(conflicts)), self)
        font = title.font()
        font.setPointSizeF(font.pointSizeF() * 1.2)
        font.setBold(True)
        title.setFont(font)
        layout.addWidget(title)
        hint = QLabel(tr("正在{}到 {}。被替换的项目会先移入回收站，可随时撤销。").format(verb, dst_dir), self)
        hint.setObjectName('tabexMutedLabel')
        hint.setWordWrap(True)
        layout.addWidget(hint)
        self.table = QTreeWidget(self)
        self.table.setHeaderLabels([tr("名称"), tr("来源"), tr("目标"), tr("处理方式")])
        self.table.setRootIsDecorated(False)
        self.table.setAlternatingRowColors(True)
        self.table.setUniformRowHeights(True)
        self.table.setTextElideMode(Qt.ElideMiddle)
        self.table.header().setStretchLastSection(False)
        self.table.header().setSectionResizeMode(0, QHeaderView.Stretch)
        for column in (1, 2, 3):
            self.table.header().setSectionResizeMode(column, QHeaderView.ResizeToContents)
        self.table.setStyleSheet(f'QTreeView::item {{ height: {max(32, self.fontMetrics().height() + 14)}px; }}')
        self._combos = {}

        for source in conflicts:
            name = os.path.basename(os.path.normpath(source))
            target = os.path.join(dst_dir, name)
            source_size, source_time, source_ns = _describe_entry(source)
            target_size, target_time, target_ns = _describe_entry(target)
            item = QTreeWidgetItem([name, f'{source_size} · {source_time}', f'{target_size} · {target_time}', ''])
            item.setToolTip(0, source)
            item.setToolTip(2, target)
            if source_ns > target_ns + 2_000_000_000:
                item.setText(1, item.text(1) + '  ' + tr("较新"))

            elif target_ns > source_ns + 2_000_000_000:
                item.setText(2, item.text(2) + '  ' + tr("较新"))
            self.table.addTopLevelItem(item)
            combo = QComboBox(self.table)
            for value, text in CONFLICT_CHOICES:
                combo.addItem(tr(text), value)
            combo.setCurrentIndex(combo.findData('rename'))
            self.table.setItemWidget(item, 3, combo)
            self._combos[source] = combo
        layout.addWidget(self.table, 1)
        row = QHBoxLayout()
        row.setSpacing(8)
        apply_label = QLabel(tr("全部："), self)
        apply_label.setObjectName('tabexMutedLabel')
        row.addWidget(apply_label)
        for value, text in CONFLICT_CHOICES:
            button = QPushButton(tr(text), self)
            button.setToolTip(tr("将所有冲突项设为“{}”").format(tr(text)))
            button.clicked.connect(lambda _checked=False, choice=value: self.set_all(choice))
            row.addWidget(button)
        row.addStretch(1)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel, parent=self)
        ok_btn = buttons.button(QDialogButtonBox.Ok)
        ok_btn.setText(tr("确定"))
        ok_btn.setObjectName('tabexPrimaryBtn')
        ok_btn.setDefault(True)
        buttons.button(QDialogButtonBox.Cancel).setText(tr("取消"))
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        row.addWidget(buttons)
        layout.addLayout(row)

    def set_all(self, value):
        for combo in self._combos.values():
            combo.setCurrentIndex(combo.findData(value))

    def actions(self):
        return {source: combo.currentData() for source, combo in self._combos.items()}


def _plan_swap_filenames(paths):
    if len(paths) != 2 or any(not os.path.isfile(path) for path in paths):
        raise ValueError(tr("请选择两个文件（不能选择文件夹）"))
    sources = [os.path.abspath(path) for path in paths]
    normalized = [os.path.normcase(path) for path in sources]
    if normalized[0] == normalized[1]:
        raise ValueError(tr("请选择两个不同的文件"))
    names = [os.path.splitext(os.path.basename(path)) for path in sources]
    targets = [os.path.join(os.path.dirname(sources[index]), names[1 - index][0] + names[index][1])
               for index in range(2)]
    if all(os.path.normcase(target) == source for target, source in zip(targets, normalized)):
        return {}
    for target in targets:
        if os.path.lexists(target) and os.path.normcase(target) not in normalized:
            raise FileExistsError(tr("重命名目标冲突: ") + target)
    return dict(zip(sources, targets))


def _swap_filenames(paths):
    plan = _plan_swap_filenames(paths)
    if not plan:
        return
    sources = list(plan)
    # 临时名保留原文件名，万一中途断电或崩溃，用户仍能认出这是哪个文件。
    temporary = os.path.join(os.path.dirname(sources[0]),
                             '.tabex-swap-' + uuid.uuid4().hex[:8] + '-' + os.path.basename(sources[0]))
    moves = [(sources[0], temporary), (sources[1], plan[sources[1]]), (temporary, plan[sources[0]])]
    completed = []
    try:
        for source, target in moves:
            if os.path.lexists(target):
                raise FileExistsError(tr("重命名目标冲突: ") + target)
            os.rename(source, target)
            completed.append((source, target))
    except OSError as error:
        rollback_errors = []
        for source, target in reversed(completed):
            try:
                if os.path.lexists(source):
                    raise FileExistsError(source)
                os.rename(target, source)
            except OSError as rollback_error:
                rollback_errors.append(f"{target} -> {source}: {rollback_error}")
        if rollback_errors:
            raise OSError(tr("交换失败：{}；恢复失败，请手动恢复：{}").format(
                error, '; '.join(rollback_errors))) from error
        raise


def _compare_directories(left_root, right_root, cancel_event, emit, *, project_mode=False, exclusions=()):
    def equal_contents(left, right, size):
        # 小文件按实际大小读取：每次 read(1 MiB) 都会先分配 1 MiB 缓冲，大量小文件时耗时翻倍。
        block = min(1024 * 1024, size + 1)
        with open(left, 'rb') as a, open(right, 'rb') as b:
            while not cancel_event.is_set():
                chunk = a.read(block)
                if chunk != b.read(block):
                    return False
                if not chunk:
                    return True
        return False

    def scan(root):
        if not os.path.isdir(root):
            raise ValueError(tr("目录不存在: ") + root)
        entries = {}

        def onerror(error):
            raise error

        if project_mode or exclusions:
            rg = detect_ripgrep()
            if not rg:
                raise ValueError(tr("工程模式和排除规则需要 ripgrep，请恢复组件或使用全量搜索"))
            task = _SearchTask(root, None, 100000, rg, project_mode, exclusions, cancel_event=cancel_event)
            # Only emit individual files: copying a missing directory wholesale would reintroduce ignored items.
            stream = iter_search_entries(task)
        else:
            stream = os.walk(root, followlinks=False, onerror=onerror)
        for directory, directories, filenames in stream:
            if cancel_event.is_set():
                return entries
            for name in directories + filenames:
                path = os.path.join(directory, name)
                relative = os.path.relpath(path, root)
                key = os.path.normcase(relative)
                is_link = os.path.islink(path) or bool(getattr(os.lstat(path), 'st_file_attributes', 0) & 0x400)
                kind = 'link' if is_link else ('directory' if name in directories else 'file')
                entries[key] = (relative, kind, path)
                if len(entries) > 100000:
                    raise ValueError(tr("目录比较超过 100000 项上限，请选择更小的目录"))
            directories[:] = [name for name in directories
                              if entries[os.path.normcase(os.path.relpath(os.path.join(directory, name), root))][1] != 'link']
        return entries

    left_entries = scan(left_root)
    if cancel_event.is_set():
        return
    right_entries = scan(right_root)
    for key in sorted(left_entries.keys() | right_entries.keys()):
        if cancel_event.is_set():
            return
        left = left_entries.get(key)
        right = right_entries.get(key)
        relative = (left or right)[0]
        if left is None:
            state = tr("仅右侧")
        elif right is None:
            state = tr("仅左侧")
        elif left[1] != right[1]:
            state = tr("类型不同")
        elif left[1] == 'link':
            state = tr("链接未比较")
        elif left[1] == 'directory':
            continue
        else:
            try:
                before_left, before_right = os.stat(left[2]), os.stat(right[2])
                same = (before_left.st_size == before_right.st_size
                        and equal_contents(left[2], right[2], before_left.st_size))
                if cancel_event.is_set():
                    return
                after_left, after_right = os.stat(left[2]), os.stat(right[2])
                signatures = lambda info: (info.st_size, info.st_mtime_ns)
                if signatures(before_left) != signatures(after_left) or signatures(before_right) != signatures(after_right):
                    state = tr("比较期间文件发生变化")
                elif same:
                    continue
                else:
                    state = tr("内容不同")
            except OSError as error:
                state = tr("读取失败: ") + str(error)
        emit((relative, state, left[2] if left else '', right[2] if right else ''))


def plan_compare_copy(rows, left_root, right_root, to_right, *, files_only=False):
    """根据比较结果行规划“复制到另一侧”。

    rows: [(相对路径, 差异, 左侧路径, 右侧路径)]。返回 (copies, replaced, skipped)：
    copies 为 {目标目录: [来源路径]}；replaced 为“内容不同”时需先移入回收站的目标文件；
    skipped 为类型不同、读取失败等不能复制的相对路径。目录整体缺失时只复制该目录，跳过其下已选子项。"""
    only_source = tr("仅左侧") if to_right else tr("仅右侧")
    differs = tr("内容不同")
    target_root = right_root if to_right else left_root
    chosen, skipped = [], []
    for relative, state, left_path, right_path in rows:
        source = left_path if to_right else right_path
        if files_only and source:
            destination = os.path.join(target_root, relative)
            source_root = left_root if to_right else right_root
            if (not os.path.isfile(source) or os.path.islink(source)
                    or os.path.normcase(os.path.realpath(source)) != os.path.normcase(
                        os.path.join(os.path.realpath(source_root), relative))
                    or os.path.normcase(os.path.realpath(destination)) != os.path.normcase(
                        os.path.join(os.path.realpath(target_root), relative))):
                skipped.append(relative)
                continue
        if source and state in (only_source, differs):
            chosen.append((relative, state, source))
        else:
            skipped.append(relative)
    copied_dirs = {os.path.normcase(relative) for relative, state, source in chosen
                   if state == only_source and os.path.isdir(source)}
    copies, replaced = {}, []
    for relative, state, source in chosen:
        parents = []
        parent = os.path.dirname(os.path.normcase(relative))
        while parent:
            parents.append(parent)
            parent = os.path.dirname(parent)
        if any(parent in copied_dirs for parent in parents):
            continue
        destination = os.path.join(target_root, os.path.dirname(relative)) if os.path.dirname(relative) else target_root
        if state == differs:
            replaced.append(os.path.join(target_root, relative))
        copies.setdefault(destination, []).append(source)
    return copies, replaced, skipped


def _start_compare_copies(owner, copies, replaced=()):
    """Submit staged replacements only for explicitly approved targets."""
    def key(path):
        return os.path.normcase(os.path.normpath(path))

    approved = {key(path) for path in replaced}
    panel = owner.get_file_task_service()
    workers = int(getattr(owner, 'config', {}).get('file_op_max_workers', 0) or 0)
    started = 0
    for destination, sources in copies.items():
        if not sources:
            continue
        try:
            os.makedirs(destination, exist_ok=True)
        except OSError as error:
            show_toast(owner, tr("目录同步"), tr("无法创建目录 {}: {}").format(destination, error), level="error")
            continue
        panel.start_task('copy', sources, destination, workers,
                         conflict_actions={source: ('overwrite' if key(os.path.join(destination,
                                           os.path.basename(os.path.normpath(source)))) in approved else 'skip')
                                           for source in sources})
        started += len(sources)
    return started


class DirectoryCompareDialog(QDialog):
    def __init__(self, parent, left_path, right_path):
        super().__init__(parent)
        self.setWindowTitle(tr("目录差异比较"))
        self.resize(940, 560)
        if '_theme' in globals():
            _theme.bind_style(self, _theme.DIALOG_CSS)
        self.cancel_event = threading.Event()
        self.results = None
        self._compared_roots = None
        self._scan_roots = None
        self._files_only = False
        self.running = False
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(10)

        # 顶部路径选择卡片（支持一键交换左右目录）
        path_card = QFrame(self)
        path_card.setObjectName('tabexCard')
        card_row = QHBoxLayout(path_card)
        card_row.setContentsMargins(12, 10, 12, 10)
        card_row.setSpacing(10)
        paths_col = QVBoxLayout()
        paths_col.setSpacing(8)
        self.paths = []
        for label, path in (("左侧", left_path), ("右侧", right_path)):
            row = QHBoxLayout()
            row.setSpacing(8)
            lbl = QLabel(tr(label), path_card)
            lbl.setMinimumWidth(36)
            row.addWidget(lbl)
            edit = QLineEdit(path, path_card)
            edit.setClearButtonEnabled(True)
            self.paths.append(edit)
            row.addWidget(edit, 1)
            browse = QPushButton(tr("浏览..."), path_card)
            browse.clicked.connect(lambda checked=False, target=edit: self.browse(target))
            row.addWidget(browse)
            paths_col.addLayout(row)
        card_row.addLayout(paths_col, 1)
        self.swap_paths_button = QPushButton(tr("⇄ 交换"), path_card)
        self.swap_paths_button.setToolTip(tr("交换左右目录路径"))
        self.swap_paths_button.clicked.connect(self.swap_sides)
        card_row.addWidget(self.swap_paths_button)
        layout.addWidget(path_card)

        from PyQt5.QtWidgets import QCheckBox
        scope = QHBoxLayout()
        self.project_mode = QCheckBox(tr("工程文件"), self)
        self.project_mode.setToolTip(tr("工程模式遵守 Git/ripgrep 忽略规则，排除隐藏项、依赖和构建目录；只返回文件"))
        self.exclusions_input = QLineEdit(self)
        self.exclusions_input.setPlaceholderText(tr("排除规则，如 build/;*.log;vendor/**"))
        self.exclusions_input.setToolTip(tr("启用工程模式或排除规则时，仅比较和复制匹配的文件，不包含空目录。"))
        self.exclusions_input.setClearButtonEnabled(True)
        scope.addWidget(self.project_mode)
        scope.addWidget(self.exclusions_input, 1)
        layout.addLayout(scope)

        self.table = QTreeWidget(self)
        self.table.setHeaderLabels([tr("相对路径"), tr("差异"), tr("左侧"), tr("右侧")])
        self.table.setRootIsDecorated(False)
        self.table.setUniformRowHeights(True)
        self.table.setAlternatingRowColors(True)
        self.table.header().setStretchLastSection(False)
        self.table.header().setSectionResizeMode(2, QHeaderView.Stretch)
        self.table.header().setSectionResizeMode(3, QHeaderView.Stretch)
        self.table.setColumnWidth(0, 220)
        self.table.setColumnWidth(1, 140)
        self.table.setSelectionMode(QTreeWidget.ExtendedSelection)
        self.table.itemDoubleClicked.connect(self.open_item)
        layout.addWidget(self.table, 1)

        from PyQt5.QtWidgets import QComboBox
        from .context_tools import configured_tools, default_tools
        compare_controls = QHBoxLayout()
        compare_controls.setSpacing(8)
        self.difference_filter = QComboBox(self)
        for label, key in (("全部差异", 'all'), ("仅左侧", 'left'), ("仅右侧", 'right'),
                           ("内容不同", 'changed'), ("错误或未比较", 'other')):
            self.difference_filter.addItem(tr(label), key)
        self.difference_filter.currentIndexChanged.connect(self.filter_differences)
        compare_controls.addWidget(self.difference_filter)
        self.compare_tool_combo = QComboBox(self)
        try:
            configured = configured_tools(getattr(parent, 'config', {}))
        except ValueError as error:
            configured = []
            show_toast(self, tr("外部工具"), str(error), level='error')
        for preset_id in ('vscode-diff', 'winmerge-files'):
            tool = next((entry for entry in configured if entry.get('id') == preset_id), None)
            if tool is None:
                tool = next(entry for entry in default_tools() if entry['id'] == preset_id)
                tool['name'] += tr("（默认预设）")
            self.compare_tool_combo.addItem(tool['name'], tool)
        compare_controls.addWidget(self.compare_tool_combo, 1)
        self.view_diff_button = QPushButton(tr("查看内容差异"), self)
        self.view_diff_button.setEnabled(False)
        self.view_diff_button.clicked.connect(self.view_content_difference)
        self.table.itemSelectionChanged.connect(self.update_diff_action)
        compare_controls.addWidget(self.view_diff_button)
        layout.addLayout(compare_controls)

        controls = QHBoxLayout()
        controls.setSpacing(8)
        self.start_button = QPushButton(tr("比较"), self)
        self.start_button.setObjectName('tabexPrimaryBtn')
        self.start_button.setDefault(True)
        self.start_button.setMinimumWidth(84)
        self.stop_button = QPushButton(tr("停止"), self)
        self.stop_button.setObjectName('tabexDangerBtn')
        self.stop_button.setEnabled(False)
        self.status = QLabel('', self)
        self.status.setObjectName('tabexMutedLabel')
        self.start_button.clicked.connect(self.start_compare)
        self.stop_button.clicked.connect(self.stop_compare)
        self.copy_right_button = QPushButton(tr("复制到右侧 →"), self)
        self.copy_left_button = QPushButton(tr("← 复制到左侧"), self)
        for button, to_right in ((self.copy_right_button, True), (self.copy_left_button, False)):
            button.setToolTip(tr("复制选中的“仅一侧存在”和“内容不同”项；覆盖前把目标旧文件移入回收站"))
            button.clicked.connect(lambda _checked=False, direction=to_right: self.copy_selected(direction))
        controls.addWidget(self.start_button)
        controls.addWidget(self.stop_button)
        controls.addWidget(self.status, 1)
        controls.addWidget(self.copy_left_button)
        controls.addWidget(self.copy_right_button)
        layout.addLayout(controls)
        self.timer = QTimer(self)
        self.timer.setInterval(60)
        self.timer.timeout.connect(self.consume_results)
        for edit in self.paths:
            edit.textChanged.connect(self._invalidate_comparison)
        self.project_mode.toggled.connect(self._invalidate_comparison)
        self.exclusions_input.textChanged.connect(self._invalidate_comparison)
        self.update_diff_action()

    def swap_sides(self):
        """交换左侧和右侧目录路径。"""
        if len(self.paths) >= 2:
            left_text, right_text = self.paths[0].text(), self.paths[1].text()
            self.paths[0].setText(right_text)
            self.paths[1].setText(left_text)

    def _invalidate_comparison(self):
        if self.running:
            self.stop_compare()
        self._scan_roots = self._compared_roots = None
        self.table.clear()
        self.status.setText(tr("目录或规则已更改，请重新比较。"))
        self.update_diff_action()

    def browse(self, target):
        from PyQt5.QtWidgets import QFileDialog
        path = QFileDialog.getExistingDirectory(self, tr("选择目录"), target.text())
        if path:
            target.setText(path)

    def start_compare(self):
        if self.running:
            return
        left, right = [edit.text().strip() for edit in self.paths]
        if not left or not right:
            self.status.setText(tr("请选择左右两个目录"))
            return
        project = self.project_mode.isChecked()
        try:
            exclusions = parse_search_exclusions(self.exclusions_input.text())
        except ValueError as error:
            self.status.setText(str(error))
            return
        self._files_only = project or bool(exclusions)
        left, right = os.path.abspath(left), os.path.abspath(right)
        self._compared_roots = None
        self._scan_roots = (left, right)
        self.cancel_event = threading.Event()
        self.results = _SearchResultQueue(self.cancel_event)
        cancel_event, results = self.cancel_event, self.results
        self.table.clear()
        self.running = True
        self.update_diff_action()
        self.start_button.setEnabled(False)
        self.stop_button.setEnabled(True)
        self.status.setText(tr("比较中"))

        def work():
            try:
                _compare_directories(left, right, cancel_event, lambda row: results.put(('row', row)),
                                     project_mode=project, exclusions=exclusions)
                results.put(('done', ''))
            except _SearchCancelled:
                pass
            except Exception as error:
                try:
                    results.put(('error', str(error)))
                except _SearchCancelled:
                    pass

        threading.Thread(target=work, daemon=True, name='DirectoryCompare').start()
        self.timer.start()

    def consume_results(self):
        if not self.running:
            return
        for _index in range(100):
            try:
                kind, payload = self.results.get_nowait()
            except queue.Empty:
                break
            if kind == 'row':
                row = QTreeWidgetItem(list(payload))
                for column, value in enumerate(payload):
                    row.setToolTip(column, value)
                self.table.addTopLevelItem(row)
                row.setHidden(not self._matches_difference(row))
            else:
                self._compared_roots = self._scan_roots if kind == 'done' else None
                self.running = False
                self.timer.stop()
                self.start_button.setEnabled(True)
                self.stop_button.setEnabled(False)
                self.status.setText(payload if kind == 'error' else tr("比较完成，差异项: ") + str(self.table.topLevelItemCount()))
                self.update_diff_action()
                break

    def stop_compare(self):
        self.cancel_event.set()
        self._compared_roots = None
        self.running = False
        self.timer.stop()
        self.start_button.setEnabled(True)
        self.stop_button.setEnabled(False)
        self.status.setText(tr("已停止"))
        self.update_diff_action()

    def _matches_difference(self, item):
        states = {'left': tr("仅左侧"), 'right': tr("仅右侧"), 'changed': tr("内容不同")}
        key = self.difference_filter.currentData()
        return (key == 'all' or (item.text(1) not in states.values() if key == 'other'
                                else item.text(1) == states[key]))

    def filter_differences(self):
        self.table.clearSelection()
        for index in range(self.table.topLevelItemCount()):
            item = self.table.topLevelItem(index)
            item.setHidden(not self._matches_difference(item))
        self.update_diff_action()

    def update_diff_action(self):
        rows = [item for item in self.table.selectedItems() if not item.isHidden()]
        valid = self._compared_roots is not None and not self.running
        self.copy_left_button.setEnabled(valid and any(r.text(1) in (tr("仅右侧"), tr("内容不同")) for r in rows))
        self.copy_right_button.setEnabled(valid and any(r.text(1) in (tr("仅左侧"), tr("内容不同")) for r in rows))
        available = (valid and len(rows) == 1 and rows[0].text(1) == tr("内容不同")
                     and bool(rows[0].text(2) and rows[0].text(3)))
        self.view_diff_button.setEnabled(available)
        self.view_diff_button.setToolTip(tr("选择一个两侧均存在且内容不同的文件") if not available
                                        else tr("使用选定工具比较左右文件，不自动复制"))

    def view_content_difference(self):
        self.update_diff_action()
        if not self.view_diff_button.isEnabled():
            return
        from .context_tools import ToolContext, launch_context_tool
        row = next(item for item in self.table.selectedItems() if not item.isHidden())
        launch_context_tool(self, self.compare_tool_combo.currentData(), ToolContext(
            cwd=os.path.dirname(row.text(2)), selected=(row.text(2), row.text(3)),
            left=self._compared_roots[0], right=self._compared_roots[1]))

    def open_item(self, item, column):
        path = item.text(3 if column == 3 else 2) or item.text(3)
        if path:
            self.parent().add_new_tab(os.path.dirname(path), select_file=os.path.basename(path))

    def copy_selected(self, to_right):
        """把选中的差异项复制到另一侧：内容不同的先把目标旧文件移入回收站，再复制。"""
        from PyQt5.QtWidgets import QMessageBox
        roots = self._compared_roots
        if self.running or roots is None:
            return
        rows = [tuple(item.text(column) for column in range(4))
                for item in self.table.selectedItems() if not item.isHidden()]
        if not rows:
            show_toast(self, tr("目录同步"), tr("请先在比较结果中选择要复制的项"), level="info")
            return
        left, right = roots
        copies, replaced, skipped = plan_compare_copy(rows, left, right, to_right, files_only=self._files_only)
        total = sum(len(sources) for sources in copies.values())
        if not total:
            show_toast(self, tr("目录同步"), tr("选中项没有可复制到该侧的内容"), level="info")
            return
        side = tr("右侧") if to_right else tr("左侧")
        message = tr("将 {} 项复制到{}。").format(total, side)
        if replaced:
            message += tr("其中 {} 个内容不同的文件会先把{}旧文件移入回收站。").format(len(replaced), side)
        if skipped:
            message += tr("{} 项类型不同或无法复制，将跳过。").format(len(skipped))
        if QMessageBox.question(self, tr("目录同步"), message + '\n' + tr("是否继续？"),
                                QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        if self._compared_roots is not roots:
            return  # The confirmation runs a nested event loop.
        owner = self.parent()
        _start_compare_copies(owner, copies, replaced)
        owner.show_file_tasks()
        self.status.setText(tr("已提交复制任务，完成后可重新比较"))

    def closeEvent(self, event):
        self.stop_compare()
        super().closeEvent(event)


def _confirm_file_preview(parent, title, description, before, after):
    import difflib
    from PyQt5.QtWidgets import QPlainTextEdit, QDialogButtonBox
    dialog = QDialog(parent)
    dialog.setWindowTitle(title)
    dialog.resize(900, 550)
    layout = QVBoxLayout(dialog)
    label = QLabel(description, dialog)
    label.setWordWrap(True)
    layout.addWidget(label)
    preview = QPlainTextEdit(dialog)
    preview.setReadOnly(True)
    preview.setLineWrapMode(QPlainTextEdit.NoWrap)
    difference = ''.join(difflib.unified_diff(before.splitlines(keepends=True), after.splitlines(keepends=True),
                                            fromfile='Before', tofile='After'))
    preview.setPlainText(difference or tr("无变化"))
    layout.addWidget(preview)
    buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel, parent=dialog)
    buttons.accepted.connect(dialog.accept)
    buttons.rejected.connect(dialog.reject)
    buttons.button(QDialogButtonBox.Ok).setText(tr("确定"))
    buttons.button(QDialogButtonBox.Cancel).setText(tr("取消"))
    buttons.button(QDialogButtonBox.Cancel).setDefault(True)
    layout.addWidget(buttons)
    accepted = dialog.exec_() == QDialog.Accepted
    dialog.deleteLater()
    return accepted


def _atomic_reviewed_write(path, expected, content):
    import tempfile
    parent = os.path.dirname(os.path.abspath(path))
    os.makedirs(parent, exist_ok=True)
    descriptor, temporary = tempfile.mkstemp(prefix='.tabex-write-', dir=parent)
    try:
        with os.fdopen(descriptor, 'wb') as target:
            target.write(content)
            target.flush()
            os.fsync(target.fileno())
        if expected is None:
            if os.path.lexists(path):
                raise FileExistsError(path)
            os.rename(temporary, path)
        else:
            if os.path.islink(path):
                raise ValueError(tr("拒绝覆盖文件链接"))
            with open(path, 'rb') as source:
                if source.read() != expected:
                    raise ValueError(tr("文件在预览后已变化，请重新读取"))
            shutil.copymode(path, temporary)
            os.replace(temporary, path)
    finally:
        if os.path.exists(temporary):
            os.remove(temporary)
