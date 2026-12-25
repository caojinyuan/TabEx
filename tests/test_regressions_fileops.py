"""TabEx 回归测试：复制/删除/重命名、目录比较与安全写入、任务面板及 AI 动作安全。

阅读方法：每个 test_ 开头的方法就是一个测试用例，下面的中文说明描述场景和预期。
assertEqual / assertTrue / assertFalse：检查实际结果是否等于预期、是否为真或为假。
assertRaises：检查危险或无效操作是否按预期报错；这里报错反而表示保护生效。
patch / SimpleNamespace：用可控的模拟对象代替外部服务或界面对象，不代表真实环境测试。
TemporaryDirectory：在临时目录中准备文件，退出后自动清理，不使用用户的工作文件。
setUp：每个用例执行前准备环境；setUpClass：同一组用例共用的环境只准备一次。

运行：python -m unittest discover -s tests -p "test_regressions_fileops.py" -v
覆盖边界：包含真实临时文件和 Qt 窗口测试，但不覆盖真实网络盘、Everything 服务、
系统回收站、完整 Explorer 交互及长时间性能压测；截图生成不等于自动验证视觉正确性。
"""

import os
from pathlib import Path
import shutil
import sys
import tempfile
import threading
import time
import types
import unittest
import uuid
from unittest.mock import Mock, patch
from PyQt5.QtCore import QThread, pyqtSignal, Qt, QTimer
from PyQt5.QtWidgets import (QApplication, QDialog, QVBoxLayout, QHBoxLayout, QLabel, QStyle, QTreeWidget,
                             QTreeWidgetItem, QPushButton)

from regression_support import app, patch_all, load_definitions
from tabexplorer.undo_journal import UndoJournal


class ShellRecycleTests(unittest.TestCase):
    def test_worker_uses_recycle_flags_and_preserves_native_progress(self):
        from tabexplorer.recycle_worker import recycle
        from win32com.shell import shellcon
        operation = Mock()
        operation.PerformOperations.return_value = None
        operation.GetAnyOperationsAborted.return_value = False
        with patch('pythoncom.CoInitialize') as initialize, \
                patch('pythoncom.CoUninitialize') as uninitialize, \
                patch('pythoncom.CoCreateInstance', return_value=operation), \
                patch('pythoncom.WrapObject', side_effect=lambda sink, _iid: sink), \
                patch('win32com.shell.shell.SHCreateItemFromParsingName', return_value=object()):
            self.assertEqual(recycle(r'C:\test\folder'), 'completed')
        sink = operation.DeleteItem.call_args.args[1]
        self.assertNotEqual(sink.PreDeleteItem(0, None), 0)
        flags = operation.SetOperationFlags.call_args.args[0]
        self.assertTrue(flags & 0x00080000)
        self.assertTrue(flags & 0x20000000)
        self.assertFalse(flags & shellcon.FOF_SILENT)
        initialize.assert_called_once()
        uninitialize.assert_called_once()

    def test_worker_reports_item_level_hresult_failure(self):
        from tabexplorer.recycle_worker import recycle
        operation = Mock()
        operation.GetAnyOperationsAborted.return_value = False

        def fail_item():
            sink = operation.DeleteItem.call_args.args[1]
            sink.PostDeleteItem(0, None, -2147467259, None)

        operation.PerformOperations.side_effect = fail_item
        with patch('pythoncom.CoInitialize'), patch('pythoncom.CoUninitialize'), \
                patch('pythoncom.CoCreateInstance', return_value=operation), \
                patch('pythoncom.WrapObject', side_effect=lambda sink, _iid: sink), \
                patch('win32com.shell.shell.SHCreateItemFromParsingName', return_value=object()):
            with self.assertRaisesRegex(OSError, '0x80004005'):
                recycle(r'C:\test\folder')

    def test_worker_treats_com_cancel_as_cancel_but_propagates_other_errors(self):
        import pywintypes
        from tabexplorer.recycle_worker import recycle

        for hresult, cancelled in ((-2147023673, True), (-2147467259, False)):
            with self.subTest(hresult=hresult):
                operation = Mock()
                operation.PerformOperations.side_effect = pywintypes.com_error(
                    hresult, 'test error', None, None)
                with patch('pythoncom.CoInitialize'), patch('pythoncom.CoUninitialize') as uninitialize, \
                        patch('pythoncom.CoCreateInstance', return_value=operation), \
                        patch('pythoncom.WrapObject', side_effect=lambda sink, _iid: sink), \
                        patch('win32com.shell.shell.SHCreateItemFromParsingName', return_value=object()):
                    if cancelled:
                        self.assertEqual(recycle(r'C:\test\folder'), 'cancelled')
                    else:
                        with self.assertRaises(pywintypes.com_error):
                            recycle(r'C:\test\folder')
                uninitialize.assert_called_once()

    def test_cancelled_worker_entry_returns_without_system_exit(self):
        import runpy
        entry = Path(__file__).resolve().parents[1] / 'TabEx.py'
        with patch.object(sys, 'argv', [str(entry), '--shell-recycle-worker', 'request', 'result']), \
                patch('tabexplorer.recycle_worker.main', return_value=0) as main:
            runpy.run_path(str(entry), run_name='__main__')
        main.assert_called_once_with('request', 'result')

    def test_cancelled_and_failed_recycle_never_report_success(self):
        import json
        from tabexplorer.fileops import FileBatchOpWorker

        for result, exit_code, cancelled, failed in (
                ({'status': 'cancelled'}, 0, True, 0),
                ({'status': 'failed', 'error': 'recycle failed'}, 1, False, 1),
                ({'status': 'completed'}, 0, False, 0)):
            with self.subTest(result=result), tempfile.TemporaryDirectory() as directory:
                source = Path(directory) / 'source'
                source.write_text('keep')

                def run(command, **_kwargs):
                    request = json.loads(Path(command[-2]).read_text(encoding='utf-8'))
                    self.assertEqual(request['path'], str(source))
                    Path(command[-1]).write_text(json.dumps(result), encoding='utf-8')
                    return types.SimpleNamespace(returncode=exit_code)

                with patch('tabexplorer.fileops.subprocess.run', side_effect=run):
                    worker = FileBatchOpWorker('shell_delete', [str(source)])
                    worker.run()
                self.assertTrue(source.exists())
                self.assertEqual(worker.cancelled, cancelled)
                self.assertEqual(worker.fail_count, failed)
                self.assertEqual(worker.ok_count, int(result['status'] == 'completed'))

    def test_background_worker_does_not_block_qt_timer(self):
        import json
        from tabexplorer.fileops import FileBatchOpWorker
        qt_app = QApplication.instance() or QApplication([])
        started = threading.Event()
        release = threading.Event()
        ticks = []

        def run(command, **_kwargs):
            started.set()
            if not release.wait(5):
                raise TimeoutError('test did not release worker')
            Path(command[-1]).write_text(json.dumps({'status': 'completed'}), encoding='utf-8')
            return types.SimpleNamespace(returncode=0)

        with tempfile.TemporaryDirectory() as directory, \
                patch('tabexplorer.fileops.subprocess.run', side_effect=run):
            worker = FileBatchOpWorker('shell_delete', [str(Path(directory) / 'item')])
            worker.start()
            try:
                self.assertTrue(started.wait(5))
                QTimer.singleShot(0, lambda: ticks.append(True))
                deadline = time.monotonic() + 5
                while not ticks and time.monotonic() < deadline:
                    qt_app.processEvents()
                self.assertTrue(ticks)
                self.assertTrue(worker.isRunning())
            finally:
                release.set()
                self.assertTrue(worker.wait(5000))

    def test_recycle_worker_entry_point_reports_invalid_input(self):
        import json
        import subprocess
        with tempfile.TemporaryDirectory() as directory:
            request = Path(directory) / 'request.json'
            result = Path(directory) / 'result.json'
            request.write_text(json.dumps({'path': str(Path(directory) / 'missing-item')}), encoding='utf-8')
            entry = Path(__file__).resolve().parents[1] / 'TabEx.py'
            process = subprocess.run([sys.executable, str(entry), '--shell-recycle-worker',
                                      str(request), str(result)], capture_output=True, timeout=30)
            self.assertNotEqual(process.returncode, 0)
            self.assertEqual(json.loads(result.read_text(encoding='utf-8'))['status'], 'failed')


class FileOperationTests(unittest.TestCase):
    """第二组：复制、删除和重命名的数据安全，共 8 个用例。"""

    def setUp(self):
        namespace = load_definitions(
            {'FileBatchOpWorker'}, QThread=QThread, pyqtSignal=pyqtSignal,
            os=os, threading=threading, time=time, shutil=shutil,
            tr=lambda value: value)
        self.worker_class = namespace['FileBatchOpWorker']

    def test_copy_cancel_removes_partial_file(self):
        """复制中途取消，不留下看似完整的目标文件或临时文件。

        场景：在临时目录创建约 2.1 MB 的文件，第一次进度回调时请求取消。
        预期：抛出取消异常，最终目标不存在，.tabex-copy- 临时文件被清理。
        """
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / 'source'
            target = Path(directory) / 'target'
            source.write_bytes(b'content' * 300000)
            worker = self.worker_class('copy', [str(source)], directory)
            worker._emit_progress = lambda name: worker.request_cancel()
            with self.assertRaisesRegex(RuntimeError, 'FILE_OP_CANCELLED'):
                worker._copy_file_task(str(source), str(target))
            self.assertFalse(target.exists())
            self.assertEqual(list(Path(directory).glob('.tabex-copy-*')), [])

    def test_copy_never_overwrites_existing_file(self):
        """复制遇到已有目标文件时，保护目标原内容。

        场景：源文件内容为 new，目标文件已经存在且内容为 old。
        预期：复制报 FileExistsError，目标仍然是 old，不被覆盖。
        """
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / 'source'
            target = Path(directory) / 'target'
            source.write_bytes(b'new')
            target.write_bytes(b'old')
            worker = self.worker_class('copy', [str(source)], directory)
            with self.assertRaises(FileExistsError):
                worker._copy_file_task(str(source), str(target))
            self.assertEqual(target.read_bytes(), b'old')

    def test_directory_retry_reuses_target_and_skips_completed_files(self):
        """目录部分失败后在原目标续作，不生成整份副本，不重复复制成功文件。"""
        with tempfile.TemporaryDirectory() as directory:
            source, destination = Path(directory) / 'source', Path(directory) / 'destination'
            source.mkdir()
            destination.mkdir()
            (source / 'good').write_bytes(b'good')
            (source / 'retry').write_bytes(b'retry')
            first = self.worker_class('copy', [str(source)], str(destination), max_workers=1)
            copy_file = first._copy_file_task

            def fail_one(source_path, target_path):
                if Path(source_path).name == 'retry':
                    raise PermissionError('busy')
                return copy_file(source_path, target_path)

            with patch.object(first, '_copy_file_task', side_effect=fail_one):
                first.run()
            self.assertEqual(first.fail_count, 1)
            original_identity = (destination / 'source' / 'good').stat().st_ino
            retry = self.worker_class('copy', first.retry_paths, str(destination), max_workers=1,
                                      resume_state=first.copy_state)
            retry.run()
            self.assertEqual(retry.fail_count, 0)
            self.assertEqual([path.name for path in destination.iterdir()], ['source'])
            self.assertEqual((destination / 'source' / 'good').stat().st_ino, original_identity)
            self.assertEqual((destination / 'source' / 'retry').read_bytes(), b'retry')

    def test_cancelled_copy_tracks_remaining_sources_for_resume(self):
        """取消后继续剩余来源，成功来源不会再次提交。"""
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / 'source'
            target = Path(directory) / 'target'
            target.mkdir()
            source.write_bytes(b'data')
            worker = self.worker_class('copy', [str(source)], str(target))
            worker.request_cancel()
            worker.run()
            self.assertTrue(worker.cancelled)
            self.assertEqual(worker.retry_paths, [str(source)])
            retry = self.worker_class('copy', worker.retry_paths, str(target), resume_state=worker.copy_state)
            retry.run()
            self.assertEqual(retry.retry_paths, [])
            self.assertEqual((target / 'source').read_bytes(), b'data')

    def test_resume_refuses_modified_completed_destination(self):
        """重试期间用户修改过已完成的目标时，保留该修改，不静默覆盖或生成副本。"""
        with tempfile.TemporaryDirectory() as directory:
            source, target = Path(directory) / 'source', Path(directory) / 'target'
            source.write_bytes(b'original')
            first = self.worker_class('copy', [str(source)], directory)
            first._copy_file_task(str(source), str(target))
            target.write_bytes(b'user edit')
            retry = self.worker_class('copy', [str(source)], directory, resume_state=first.copy_state)
            with self.assertRaises(FileExistsError):
                retry._copy_file_task(str(source), str(target))
            self.assertEqual(target.read_bytes(), b'user edit')

    def test_disk_full_preserves_source_and_removes_partial_output(self):
        """磁盘空间不足时来源不变、目标不存在，失败来源仍可重试。"""
        import errno
        with tempfile.TemporaryDirectory() as directory:
            source, destination = Path(directory) / 'source', Path(directory) / 'destination'
            source.write_bytes(b'original')
            destination.mkdir()
            worker = self.worker_class('copy', [str(source)], str(destination))
            with patch('tempfile.mkstemp', side_effect=OSError(errno.ENOSPC, 'disk full')):
                worker.run()
            self.assertEqual(worker.fail_count, 1)
            self.assertEqual(worker.retry_paths, [str(source)])
            self.assertEqual(source.read_bytes(), b'original')
            self.assertEqual(list(destination.iterdir()), [])

    def test_source_change_during_copy_does_not_publish_partial_file(self):
        """复制时来源内容变化会报错，不能把混合内容作为成功结果发布。"""
        with tempfile.TemporaryDirectory() as directory:
            source, target = Path(directory) / 'source', Path(directory) / 'target'
            source.write_bytes(b'a' * (2 * 1024 * 1024))
            worker = self.worker_class('copy', [str(source)], directory)
            changed = []

            def change_source(name):
                if not changed:
                    changed.append(True)
                    source.write_bytes(b'changed')

            worker._emit_progress = change_source
            with self.assertRaises(OSError):
                worker._copy_file_task(str(source), str(target))
            self.assertFalse(target.exists())
            self.assertEqual(list(Path(directory).glob('.tabex-copy-*')), [])

    def test_copy_into_descendant_rejected(self):
        """拒绝把目录复制到自己的子目录，避免递归自复制。

        场景：选择父目录作为源，把其中的 child 子目录作为目标位置。
        预期：任务记录一次失败，child 内没有生成复制内容。
        """
        with tempfile.TemporaryDirectory() as directory:
            child = Path(directory) / 'child'
            child.mkdir()
            worker = self.worker_class('copy', [directory], str(child))
            worker.run()
            self.assertEqual(worker.fail_count, 1)
            self.assertEqual(list(child.iterdir()), [])

    def test_delete_uses_recycle_bin_only(self):
        """普通删除不会绕过回收站接口直接删除文件。

        场景：把 send2trash 模拟成成功返回但不实际移动文件的函数。
        预期：任务记录成功且源文件仍存在；不验证 Windows 回收站的真实移动行为。
        """
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / 'source'
            source.write_bytes(b'keep')
            trash = types.SimpleNamespace(send2trash=lambda path: None)
            with patch.dict('sys.modules', {'send2trash': trash}):
                worker = self.worker_class('delete', [str(source)])
                worker.run()
            self.assertTrue(source.exists())
            self.assertEqual(worker.ok_count, 1)

    def test_directory_copy_reports_actual_bytes(self):
        """复制目录时，字节统计正确且空目录被保留。

        场景：源目录包含一个空目录，以及大小分别为 3 和 4 字节的文件。
        预期：无失败，已复制与总字节数均为 7，目标中存在对应空目录。
        """
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / 'source'
            destination = Path(directory) / 'destination'
            source.mkdir()
            destination.mkdir()
            (source / 'empty').mkdir()
            (source / 'one').write_bytes(b'123')
            (source / 'two').write_bytes(b'4567')
            worker = self.worker_class('copy', [str(source)], str(destination))
            worker.run()
            self.assertEqual(worker.fail_count, 0)
            self.assertEqual(worker.bytes_done, 7)
            self.assertEqual(worker.bytes_total, 7)
            self.assertTrue((destination / 'source' / 'empty').is_dir())

    def test_rename_preflight_preserves_all_sources_on_collision(self):
        """重命名前发现目标重名时，不修改任何一方的内容。

        场景：尝试把 old 重命名为已存在的 new，两者各有不同内容。
        预期：任务记录一次失败，old 和 new 的内容都保持不变。
        """
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / 'old'
            target = Path(directory) / 'new'
            source.write_bytes(b'original')
            target.write_bytes(b'existing')
            worker = self.worker_class('rename', [str(source)])
            worker.rename_plan = {str(source): str(target)}
            worker.run()
            self.assertEqual(worker.fail_count, 1)
            self.assertEqual(source.read_bytes(), b'original')
            self.assertEqual(target.read_bytes(), b'existing')

    def test_recycle_failure_never_falls_back_to_permanent_delete(self):
        """回收站操作失败时，绝不自动改为永久删除。

        场景：模拟 send2trash 抛出“回收站不可用”的错误。
        预期：任务记录失败，源文件仍然存在。
        """
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / 'keep'
            source.write_bytes(b'original')

            def fail_trash(path):
                raise OSError('recycle unavailable')

            with patch.dict('sys.modules', {'send2trash': types.SimpleNamespace(send2trash=fail_trash)}):
                worker = self.worker_class('delete', [str(source)])
                worker.run()
            self.assertEqual(worker.fail_count, 1)
            self.assertTrue(source.exists())

    def test_permanent_delete_refuses_reparse_directory(self):
        """永久删除拒绝目录链接，避免误删链接指向的数据。

        场景：模拟目录链接检测返回 True，再请求永久删除该目录。
        预期：任务记录失败，目录内文件保留；不创建或遍历真实系统链接。
        """
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / 'keep'
            source.write_bytes(b'original')
            worker = self.worker_class('permanent_delete', [directory])
            with patch.object(worker, '_is_reparse_path', return_value=True):
                worker.run()
            self.assertEqual(worker.fail_count, 1)
            self.assertTrue(source.exists())


class CompareAndWriteTests(unittest.TestCase):
    """第三组：目录比较、预览后的安全写入和重命名计划，共 4 个用例。"""

    def setUp(self):
        self.namespace = load_definitions({'_compare_directories', '_atomic_reviewed_write'},
                                          os=os, shutil=shutil, tr=lambda value: value)

    def test_compare_detects_content_and_missing_files(self):
        """目录比较能找到内容差异和单侧项目，排除相同文件。

        场景：两侧准备相同文件、同大小但内容不同的文件、单侧目录和单侧文件。
        预期：差异结果只包含 changed、only-left、only-right 三项。
        """
        with tempfile.TemporaryDirectory() as directory:
            left, right = Path(directory) / 'left', Path(directory) / 'right'
            left.mkdir()
            right.mkdir()
            (left / 'same').write_bytes(b'same')
            (right / 'same').write_bytes(b'same')
            (left / 'changed').write_bytes(b'123')
            (right / 'changed').write_bytes(b'456')
            (left / 'only-left').mkdir()
            (right / 'only-right').write_bytes(b'right')
            results = []
            self.namespace['_compare_directories'](str(left), str(right), threading.Event(), results.append)
            self.assertEqual({row[0] for row in results}, {'changed', 'only-left', 'only-right'})

    def test_reviewed_write_rejects_external_edit(self):
        """文件在预览后被外部修改时，拒绝用旧预览结果覆盖。

        场景：写入接口预期旧内容为 original，磁盘实际内容却是 external edit。
        预期：抛出错误，保留外部修改，且清理 .tabex-write- 临时文件。
        """
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / 'file'
            target.write_bytes(b'external edit')
            with self.assertRaises(ValueError):
                self.namespace['_atomic_reviewed_write'](str(target), b'original', b'AI edit')
            self.assertEqual(target.read_bytes(), b'external edit')
            self.assertEqual(list(Path(directory).glob('.tabex-write-*')), [])

    def test_reviewed_write_success_and_new_file_collision(self):
        """原子写入支持新建和更新，但新建模式不能覆盖已有文件。

        场景：新建文件，按匹配的旧内容更新，再尝试按新建模式覆盖。
        预期：前两步成功，第三步拒绝；最终内容及 CRLF 换行字节保持正确。
        """
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / 'file'
            write = self.namespace['_atomic_reviewed_write']
            write(str(target), None, b'original\r\n')
            write(str(target), b'original\r\n', b'changed\r\n')
            with self.assertRaises(FileExistsError):
                write(str(target), None, b'overwrite')
            self.assertEqual(target.read_bytes(), b'changed\r\n')

    def test_rename_plan_rejects_collision_and_invalid_names(self):
        """重命名预览计划拒绝重名和非法名称，正常替换则生成映射。

        场景：分别尝试改成已选中的 new.txt、Windows 保留名称 NUL.txt，以及合法新名。
        预期：前两种报错，合法情况返回 old.txt 到 new.txt 的映射；此处不实际重命名。
        """
        from tabexplorer.batch_rename import build_rename_rows, plan_from_rows

        def plan(paths, find_text, replacement):
            return plan_from_rows(build_rename_rows(paths, find_text, replacement))

        with self.assertRaises(ValueError):
            plan([r'C:\test\old.txt', r'C:\test\new.txt'], 'old', 'new')
        with self.assertRaises(ValueError):
            plan([r'C:\test\old.txt'], 'old', 'NUL')
        self.assertEqual(plan([r'C:\test\old.txt'], 'old', 'new'),
                         {r'C:\test\old.txt': r'C:\test\new.txt'})


class TaskPanelTests(unittest.TestCase):
    """第四组：全局文件任务面板与真实后台线程配合，共 1 个用例。"""

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_panel_releases_worker_only_after_thread_finishes(self):
        """后台复制完成后，任务面板清除工作线程引用。

        场景：创建真实 Qt 任务面板和复制线程，处理界面事件等待完成，最多 5 秒。
        预期：面板没有运行中任务，worker 引用已清空，目标文件存在。
        """
        from tabexplorer.file_task_service import FileTaskService

        namespace = load_definitions(
            {'FileBatchOpWorker', 'FileTaskPanel', '_format_duration'}, QThread=QThread, pyqtSignal=pyqtSignal,
            FileTaskService=FileTaskService,
            os=os, threading=threading, time=time, shutil=shutil, tr=lambda value: value, uuid=uuid,
            QDialog=QDialog, QVBoxLayout=QVBoxLayout, QHBoxLayout=QHBoxLayout, QLabel=QLabel, QStyle=QStyle,
            QTreeWidget=QTreeWidget, QTreeWidgetItem=QTreeWidgetItem, QPushButton=QPushButton,
            QTimer=QTimer, Qt=Qt, format_file_size=lambda value: str(value), UndoJournal=UndoJournal,
            notify_file_task_result=lambda *_: None)
        namespace['_search_cache'] = types.SimpleNamespace(clear=lambda: None)
        namespace['_diagnostic_event'] = lambda *args: None
        panel = namespace['FileTaskPanel'](None)
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / 'source'
            source.write_bytes(b'123')
            destination = Path(directory) / 'destination'
            destination.mkdir()
            panel.start_task('copy', [str(source)], str(destination))
            deadline = time.monotonic() + 5
            while panel.has_running_tasks() and time.monotonic() < deadline:
                self.app.processEvents()
            self.assertFalse(panel.has_running_tasks())
            self.assertIsNone(panel.records[0]['worker'])
            self.assertTrue((destination / 'source').exists())
            self.assertIn('成功 1 项，失败 0 项', panel.row_for(panel.records[0]).text(2))
            self.assertFalse(panel.cancel_button.isEnabled())
            self.assertFalse(panel.retry_button.isEnabled())
            self.assertFalse(panel.errors_button.isEnabled())
            self.assertTrue(panel.clear_button.isEnabled())
            self.assertEqual(panel.task_counts(), (0, 0))
            panel.clear_completed()
            self.assertFalse(panel.clear_button.isEnabled())
        panel.close()

    def test_global_task_limit_and_queued_cancellation(self):
        """多个任务只同时执行两个，取消排队项不会进入文件复制。"""
        panel = app.FileTaskPanel(None)
        release = threading.Event()
        entered = threading.Event()
        started = []
        guard = threading.Lock()

        def blocked_copy(worker, source, target):
            with guard:
                started.append(source)
                if len(started) == 2:
                    entered.set()
            release.wait(3)

        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / 'source'
            source.write_bytes(b'data')
            with patch.object(app.FileBatchOpWorker, '_copy_file_task', blocked_copy):
                for _index in range(3):
                    panel.start_task('copy', [str(source)], directory)
                try:
                    self.assertTrue(entered.wait(2))
                    self.assertEqual(len(started), 2)
                    self.assertFalse(panel.records[-1]['started'])
                    panel.select_record(panel.records[-1])
                    panel.cancel_selected()
                    deadline = time.monotonic() + 2
                    while not panel.records[-1]['done'] and time.monotonic() < deadline:
                        self.app.processEvents()
                    self.assertTrue(panel.records[-1]['cancelled'])
                    self.assertEqual(len(started), 2)
                finally:
                    release.set()
                    deadline = time.monotonic() + 3
                    while panel.has_running_tasks() and time.monotonic() < deadline:
                        self.app.processEvents()
                    self.assertFalse(panel.has_running_tasks())
        panel.close()


class AiActionSafetyTests(unittest.TestCase):
    """AI 助手执行动作的目录范围与危险操作确认，共 5 个用例。只在临时目录操作，不运行真实脚本或 Git。"""

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.module = app

    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.base = self.root / 'work'
        self.outside = self.root / 'outside'
        self.base.mkdir()
        self.outside.mkdir()
        self.secret = self.outside / 'secret.txt'
        self.secret.write_text('SECRET', encoding='utf-8')
        self.scope_error = self.module.tr("超出当前目录范围: {}").format('')

    def host(self, confirm=False):
        panel = self.module.ChatPanel
        host = types.SimpleNamespace(main_window=Mock(), _get_action_base_dir=lambda: str(self.base),
                                     _confirm_danger_action=Mock(return_value=confirm),
                                     _run_git_command=Mock(return_value=(True, 'ok', '')))
        for name in ('_resolve_action_path', '_resolve_git_repo_dir', '_apply_actions'):
            setattr(host, name, types.MethodType(getattr(panel, name), host))
        return host

    def test_paths_are_limited_to_current_directory(self):
        """相对路径按当前目录解析；上级目录、目录外绝对路径和同前缀的兄弟目录都被拒绝。"""
        resolve = self.host()._resolve_action_path
        self.assertEqual(resolve('sub/a.txt'), (str(self.base / 'sub' / 'a.txt'), None))
        self.assertEqual(resolve('.'), (str(self.base), None))
        sibling = self.root / 'work2'
        sibling.mkdir()
        for raw in ('..\\outside\\secret.txt', str(self.secret), str(sibling / 'x.txt'), f'"{self.root}"'):
            with self.subTest(raw=raw):
                path, error = resolve(raw)
                self.assertIsNone(path)
                self.assertIn(self.scope_error, error)
        self.assertEqual(resolve('  ')[0], None)

    def test_directory_links_cannot_escape_current_directory(self):
        """当前目录中指向目录外的目录联接（junction）被拒绝；指向目录内部的联接仍可使用。"""
        import _winapi
        escape, alias, inner = self.base / 'escape', self.base / 'alias', self.base / 'inner'
        inner.mkdir()
        try:
            _winapi.CreateJunction(str(self.outside), str(escape))
            _winapi.CreateJunction(str(inner), str(alias))
        except (AttributeError, OSError) as error:
            self.skipTest(f'无法创建目录联接: {error}')
        self.addCleanup(os.rmdir, alias)
        self.addCleanup(os.rmdir, escape)
        host = self.host()
        path, error = host._resolve_action_path('escape\\secret.txt')
        self.assertIsNone(path)
        self.assertIn(self.scope_error, error)
        text, feedable = host._apply_actions('[READ_FILE: escape\\secret.txt]')
        self.assertNotIn('SECRET', text)
        self.assertEqual(len(feedable), 1)
        self.assertEqual(host._resolve_action_path('alias')[1], None)

    def test_out_of_scope_actions_do_not_touch_files(self):
        """读取、列目录、建目录、写文件和 Git 查询超出当前目录时都只返回错误，不读取内容也不创建文件。"""
        host = self.host(confirm=True)
        content = '\n'.join([f'[READ_FILE: {self.secret}]', '[LIST_DIR: ..]', '[MKDIR: ..\\made]',
                             '[WRITE_FILE: ..\\new.txt|data]', '[GIT_STATUS: ..]'])
        text, feedable = host._apply_actions(content)
        self.assertNotIn('SECRET', text)
        self.assertEqual(text.count(self.scope_error), 5)
        self.assertEqual(len(feedable), 3)
        self.assertFalse((self.root / 'made').exists())
        self.assertFalse((self.root / 'new.txt').exists())
        host._run_git_command.assert_not_called()

    def test_dangerous_actions_need_confirmation_and_keep_arguments(self):
        """删除、运行脚本及所有会改动仓库的 Git 指令各确认一次；拒绝时不执行，同意后参数原样传递且不能注入选项。"""
        victim = self.base / 'victim.txt'
        victim.write_text('keep', encoding='utf-8')
        script = self.base / 'run.bat'
        script.write_text('@echo off', encoding='utf-8')
        commands = ['[DELETE: victim.txt]', f'[RUN_SCRIPT: {script}]', '[GIT_ADD: .|-A]', '[GIT_COMMIT: .|fix: x]',
                    '[GIT_SWITCH: .|main]', '[GIT_RESTORE: .|a.txt]', '[GIT_RESET_SOFT: .]',
                    '[GIT_PULL: .|origin|main]', '[GIT_PUSH: .|origin]']
        trash = Mock()
        with patch.dict(sys.modules, {'send2trash': types.SimpleNamespace(send2trash=trash)}), \
                patch_all('launch_detached') as launch:
            refused = self.host(confirm=False)
            text, _ = refused._apply_actions('\n'.join(commands))
            self.assertEqual(refused._confirm_danger_action.call_count, len(commands))
            refused._run_git_command.assert_not_called()
            trash.assert_not_called()
            launch.assert_not_called()
            self.assertTrue(victim.exists())
            self.assertIn(self.module.tr("⏸ 已取消删除: {}").format(str(victim)), text)
            accepted = self.host(confirm=True)
            accepted._apply_actions('\n'.join(commands))
        trash.assert_called_once_with(str(victim))
        launch.assert_called_once_with([str(script)], cwd=str(self.base))
        repo = str(self.base)
        self.assertEqual([call.args for call in accepted._run_git_command.call_args_list], [
            (repo, ['add', '--', '-A']), (repo, ['commit', '-m', 'fix: x']), (repo, ['switch', 'main']),
            (repo, ['restore', '--', 'a.txt']), (repo, ['reset', '--soft', 'HEAD~1']),
            (repo, ['pull', 'origin', 'main']), (repo, ['push', 'origin'])])
        self.assertEqual(accepted._run_git_command.call_args_list[-1].kwargs, {'timeout_sec': 60})

    def test_file_writes_need_preview_and_refuse_large_overwrite(self):
        """已有大于 5KB 的文件拒绝整体覆盖；写入和补丁需预览确认；补丁目标不唯一或预览取消时不改文件。"""
        big = self.base / 'big.txt'
        big.write_text('x' * 6000, encoding='utf-8')
        duplicate = self.base / 'dup.txt'
        duplicate.write_text('a-a', encoding='utf-8')
        host = self.host()
        with patch_all('_confirm_file_preview', return_value=True) as preview:
            host._apply_actions('[WRITE_FILE: big.txt|small]\n[WRITE_FILE: note.txt|hello]\n'
                                '[PATCH_FILE: note.txt|hello|hi]\n[PATCH_FILE: dup.txt|a|b]')
        self.assertEqual(big.read_text(encoding='utf-8'), 'x' * 6000)
        self.assertEqual((self.base / 'note.txt').read_text(encoding='utf-8'), 'hi')
        self.assertEqual(duplicate.read_text(encoding='utf-8'), 'a-a')
        self.assertEqual(preview.call_count, 2)
        with patch_all('_confirm_file_preview', return_value=False):
            text, _ = host._apply_actions('[WRITE_FILE: other.txt|data]')
        self.assertFalse((self.base / 'other.txt').exists())
        self.assertIn(self.module.tr("已取消写入: "), text)

    def test_scripts_and_git_targets_cannot_escape_scope(self):
        """同意确认也不能运行目录外脚本或用 Git pathspec 越过授权目录。"""
        host = self.host(confirm=True)
        with patch_all('launch_detached') as launch:
            host._apply_actions(f'[RUN_SCRIPT: {self.secret}]\n'
                                '[GIT_RESTORE: .|..\\outside\\secret.txt]\n'
                                '[GIT_ADD: .|:(top)secret.txt]\n'
                                '[GIT_RESTORE: .|*]')
        launch.assert_not_called()
        host._run_git_command.assert_not_called()
        host._confirm_danger_action.assert_not_called()

    def test_captured_action_directory_survives_tab_switch(self):
        """回复期间切换标签后，相对路径仍属于发起请求时的目录。"""
        host = self.host()
        host._action_base_dir = str(self.base)
        host.main_window.get_current_tab_widget.return_value = types.SimpleNamespace(current_path=str(self.outside))
        host._get_action_base_dir = types.MethodType(self.module.ChatPanel._get_action_base_dir, host)
        self.assertEqual(host._resolve_action_path('note.txt'), (str(self.base / 'note.txt'), None))

    def test_actions_run_off_gui_thread_and_cancellation_releases_confirmation(self):
        """慢 Git 不占用界面线程；关闭确认等待时取消可以让工作线程退出。"""
        entered, release = threading.Event(), threading.Event()
        observed = []
        worker = self.module.AiActionWorker('[GIT_STATUS: .]', str(self.base))

        def slow_git(*arguments):
            observed.append(QThread.currentThread() == self.app.thread())
            entered.set()
            release.wait(3)
            return True, 'ok', ''

        worker._run_git_command = slow_git
        worker.start()
        try:
            self.assertTrue(entered.wait(2))
            timer_called = []
            QTimer.singleShot(0, lambda: timer_called.append(True))
            self.app.processEvents()
            self.assertEqual(timer_called, [True])
            self.assertEqual(observed, [False])
        finally:
            release.set()
            self.assertTrue(worker.wait(3000))
        worker = self.module.AiActionWorker('[GIT_ADD: .|note.txt]', str(self.base))
        worker.start()
        worker.cancel()
        self.assertTrue(worker.wait(3000))

    def test_git_options_are_rejected_before_starting_a_process(self):
        """分支、提交和远程参数不能被解释为 Git 命令选项。"""
        host = self.host()
        with patch('shutil.which', return_value='git'), patch('subprocess.Popen') as process:
            for arguments in (['reset', '--soft', '--hard'], ['push', '--all'], ['switch', '--detach']):
                result = self.module.ChatPanel._run_git_command(host, str(self.base), arguments)
                self.assertFalse(result[0])
        process.assert_not_called()

    def test_virtual_directory_never_falls_back_to_program_directory(self):
        """虚拟目录没有文件授权范围，不会隐式改为程序所在目录。"""
        host = self.host()
        host.main_window.get_current_tab_widget.return_value = types.SimpleNamespace(current_path='shell:MyComputerFolder')
        host._get_action_base_dir = types.MethodType(self.module.ChatPanel._get_action_base_dir, host)
        with patch('os.path.isdir') as isdir:
            self.assertEqual(host._get_action_base_dir(), '')
        isdir.assert_not_called()
        self.assertIsNone(host._resolve_action_path('note.txt')[0])

    def test_whole_repository_operations_reject_parent_repository(self):
        """当前授权范围是仓库子目录时，整仓库写操作不允许影响父目录。"""
        host = self.host()

        def process(*arguments, **keywords):
            keywords['stdout'].write(str(self.root).encode('utf-8'))
            return types.SimpleNamespace(poll=lambda: 0, wait=lambda: 0, returncode=0)

        with patch('shutil.which', return_value='git'), patch('subprocess.Popen', side_effect=process) as launch:
            result = self.module.ChatPanel._run_git_command(host, str(self.base), ['commit', '-m', 'test'])
        self.assertFalse(result[0])
        self.assertEqual(launch.call_count, 1)
        self.assertIn('rev-parse', launch.call_args.args[0])

    def test_real_panel_dispatches_confirmation_on_gui_thread(self):
        """真实聊天面板从后台请求确认，确认槽在 UI 线程运行，取消后不执行 Git。"""
        owner = types.SimpleNamespace(config={'ai_chat': {}},
                                      get_current_tab_widget=lambda: types.SimpleNamespace(current_path=str(self.base)))
        with patch.object(self.module.ChatPanel, '_load_history'), \
                patch.object(self.module.ChatPanel, '_load_workflow_templates', return_value={}):
            panel = self.module.ChatPanel(owner)
        panel._schedule_save_history = Mock()
        self.addCleanup(panel.close)
        observed = []
        panel._confirm_danger_action = lambda *args: observed.append(QThread.currentThread() == self.app.thread()) or False
        panel._action_base_dir = str(self.base)
        panel._on_response('[GIT_ADD: .|note.txt]')
        deadline = time.monotonic() + 3
        while panel._action_worker is not None and time.monotonic() < deadline:
            self.app.processEvents()
        self.assertIsNone(panel._action_worker)
        self.assertEqual(observed, [True])
        self.assertTrue(panel.send_btn.isEnabled())

    def test_open_directory_uses_request_tab_instead_of_new_active_tab(self):
        """等待回复时切换标签，导航操作仍发送给原标签，不改变新活动标签。"""
        import weakref
        from PyQt5.QtWidgets import QWidget
        tab, other = QWidget(), QWidget()
        tab.navigate_to, other.navigate_to = Mock(), Mock()
        host = types.SimpleNamespace(_closing=False, _request_cancelled=False, _action_worker=None,
                                     sender=lambda: None, _action_tab_ref=weakref.ref(tab), main_window=Mock())
        host.main_window.get_current_tab_widget.return_value = other
        request = {'kind': 'open', 'arguments': (str(self.base),), 'ready': threading.Event(), 'result': False}
        self.module.ChatPanel._handle_action_ui(host, request)
        tab.navigate_to.assert_called_once_with(str(self.base), skip_async_check=True)
        other.navigate_to.assert_not_called()
        self.assertTrue(request['ready'].is_set())
        self.assertTrue(request['result'])
        tab.close()
        other.close()


if __name__ == '__main__':
    unittest.main()
