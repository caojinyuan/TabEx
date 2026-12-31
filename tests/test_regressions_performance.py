"""TabEx 回归测试：性能约束与性能/交互优化。

阅读方法：每个 test_ 开头的方法就是一个测试用例，下面的中文说明描述场景和预期。
assertEqual / assertTrue / assertFalse：检查实际结果是否等于预期、是否为真或为假。
assertRaises：检查危险或无效操作是否按预期报错；这里报错反而表示保护生效。
patch / SimpleNamespace：用可控的模拟对象代替外部服务或界面对象，不代表真实环境测试。
TemporaryDirectory：在临时目录中准备文件，退出后自动清理，不使用用户的工作文件。
setUp：每个用例执行前准备环境；setUpClass：同一组用例共用的环境只准备一次。

运行：python -m unittest discover -s tests -p "test_regressions_performance.py" -v
覆盖边界：包含真实临时文件和 Qt 窗口测试，但不覆盖真实网络盘、Everything 服务、
系统回收站、完整 Explorer 交互及长时间性能压测；截图生成不等于自动验证视觉正确性。
"""

import os
from pathlib import Path
import sys
import tempfile
import threading
import time
import types
import unittest
from unittest.mock import Mock, patch
from PyQt5.QtCore import QObject, pyqtSignal
from PyQt5.QtWidgets import QApplication

from regression_support import app, patch_all


class PerformanceContractTests(unittest.TestCase):
    """性能约束：检查资源上限和调度行为，不用机器相关的毫秒耗时判断快慢。"""

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.module = app

    def test_shell_worker_job_limits_and_cleans_up_its_worker(self):
        import ctypes
        import subprocess
        from tabexplorer.shell_worker_job import ShellWorkerJob, _CpuRate

        script = (
            "import sys, time; "
            "from tabexplorer.shell_worker_job import join_shell_worker_job; "
            "join_shell_worker_job(sys.argv[1]); "
            "open(sys.argv[2], 'w').close(); "
            "time.sleep(60)"
        )
        with tempfile.TemporaryDirectory() as directory:
            ready = os.path.join(directory, 'ready')
            job = ShellWorkerJob(100)
            worker = None
            try:
                rate = _CpuRate()
                self.assertTrue(job._kernel.QueryInformationJobObject(
                    job._handle, 15, ctypes.byref(rate), ctypes.sizeof(rate), None))
                self.assertEqual((rate.flags & 5, rate.rate), (5, 100))
                worker = subprocess.Popen([sys.executable, '-c', script, job.name, ready],
                                          stdout=subprocess.PIPE, stderr=subprocess.PIPE)
                deadline = time.monotonic() + 15
                while not os.path.exists(ready) and worker.poll() is None and time.monotonic() < deadline:
                    time.sleep(0.05)
                if not os.path.exists(ready):
                    if worker.poll() is None:
                        self.fail('Shell worker did not join the job within 15 seconds')
                    self.fail(f'Shell worker failed to join the job: {worker.stderr.read().decode()}')
                job.set_cpu_rate(500)
                self.assertTrue(job._kernel.QueryInformationJobObject(
                    job._handle, 15, ctypes.byref(rate), ctypes.sizeof(rate), None))
                self.assertEqual((rate.flags & 5, rate.rate), (5, 500))
                job.close()
                worker.wait(timeout=5)
            finally:
                job.close()
                if worker is not None:
                    if worker.poll() is None:
                        worker.kill()
                    worker.communicate(timeout=5)

    def test_shell_worker_job_rejects_invalid_cpu_rates(self):
        from tabexplorer.shell_worker_job import ShellWorkerJob, join_shell_worker_job

        with ShellWorkerJob() as job:
            for value in (0, 10001, True, 1.5):
                with self.subTest(value=value), self.assertRaises(ValueError):
                    job.set_cpu_rate(value)
        with self.assertRaises(RuntimeError):
            job.set_cpu_rate(100)
        with self.assertRaises(ValueError):
            join_shell_worker_job('other-job')

    def test_shell_worker_job_does_not_reconfigure_an_existing_job(self):
        import ctypes
        import uuid
        from tabexplorer.shell_worker_job import ShellWorkerJob, _CpuRate

        job_id = uuid.uuid4()
        with patch('tabexplorer.shell_worker_job.uuid.uuid4') as random_id:
            random_id.return_value = job_id
            with ShellWorkerJob(100) as original:
                with self.assertRaisesRegex(RuntimeError, 'already in use'):
                    ShellWorkerJob(500)
                rate = _CpuRate()
                self.assertTrue(original._kernel.QueryInformationJobObject(
                    original._handle, 15, ctypes.byref(rate), ctypes.sizeof(rate), None))
                self.assertEqual((rate.flags & 5, rate.rate), (5, 100))

    def test_shell_worker_only_starts_when_system_is_idle(self):
        from tabexplorer.shell_worker_host import ShellViewWorker

        worker = ShellViewWorker()
        with patch('tabexplorer.shell_worker_host._system_idle', return_value=False), \
             patch('tabexplorer.shell_worker_host.ShellWorkerJob') as job:
            self.assertFalse(worker.start(1, 100, 100, r'C:\example'))
            job.assert_not_called()
        self.assertEqual(worker._phase, 'new')

    def test_shell_worker_cancels_pending_work_when_input_resumes(self):
        from tabexplorer.shell_worker_host import ShellViewWorker

        worker = ShellViewWorker()
        worker._phase = 'navigating'
        worker._job = Mock()
        job = worker._job
        cancelled = Mock()
        worker.cancelled.connect(cancelled)
        with patch('tabexplorer.shell_worker_host._system_idle', return_value=False):
            worker._check_idle()
        job.close.assert_called_once()
        cancelled.assert_called_once()
        self.assertEqual(worker._phase, 'stopped')

    def test_shell_worker_still_kills_process_if_job_close_fails(self):
        from PyQt5.QtCore import QProcess
        from tabexplorer.shell_worker_host import ShellViewWorker

        worker = ShellViewWorker()
        worker._phase = 'navigating'
        worker._job = Mock()
        worker._job.close.side_effect = OSError('close failed')
        worker._process = Mock()
        worker._process.state.return_value = QProcess.Running
        process = worker._process
        failed = Mock()
        worker.failed.connect(failed)
        with patch('tabexplorer.shell_worker_host._retain_process') as retain:
            worker.stop()
        process.kill.assert_called_once()
        retain.assert_called_once_with(process)
        self.assertIn('close failed', failed.call_args.args[0])

    def test_shell_worker_rejects_stale_navigation_result(self):
        from tabexplorer.shell_worker_host import ShellViewWorker

        worker = ShellViewWorker()
        worker._phase = 'navigating'
        worker._target = (1, 100, 100, r'C:\expected')
        with self.assertRaisesRegex(ValueError, 'different path'):
            worker._handle({'event': 'navigated', 'request': 1, 'url': 'file:///C:/other'})
        self.assertEqual(worker._phase, 'navigating')
        events = []
        worker.message_received.connect(events.append)
        worker._handle({'event': 'navigated', 'request': 1, 'url': 'file:///C:/expected'})
        self.assertEqual(worker._phase, 'ready')
        self.assertEqual(len(events), 1)

    def test_shell_worker_selection_is_requested_fresh_and_correlated(self):
        from tabexplorer.shell_worker_host import ShellViewWorker

        worker = ShellViewWorker()
        worker._phase = 'ready'
        worker._current_url = 'file:///C:/work'
        results = []
        worker.selection_received.connect(lambda request, paths: results.append((request, paths)))
        with patch.object(worker, '_send') as send:
            request = worker.request_selection()
            send.assert_called_once_with(action='get_selection', request=request)
            with self.assertRaises(RuntimeError):
                worker.request_selection()
        worker._handle({'event': 'selected_paths', 'request': request - 1,
                        'url': 'file:///C:/work', 'paths': [r'C:\work\old']})
        self.assertEqual(results, [])
        worker._handle({'event': 'selected_paths', 'request': request,
                        'url': 'file:///C:/work', 'paths': [r'C:\work\new']})
        self.assertEqual(results, [(request, [r'C:\work\new'])])
        worker.stop()

    def test_shell_worker_discards_selection_after_navigation(self):
        from tabexplorer.shell_worker_host import ShellViewWorker

        worker = ShellViewWorker()
        worker._phase = 'ready'
        worker._current_url = 'file:///C:/old'
        results, failures = [], []
        worker.selection_received.connect(lambda *args: results.append(args))
        worker.selection_failed.connect(lambda *args: failures.append(args))
        with patch.object(worker, '_send'):
            request = worker.request_selection()
        worker._handle({'event': 'navigated', 'request': None, 'url': 'file:///C:/new'})
        worker._handle({'event': 'selected_paths', 'request': request,
                        'url': 'file:///C:/old', 'paths': [r'C:\old\file']})
        self.assertEqual(results, [])
        self.assertEqual(failures[0][0], request)
        self.assertIn('navigated', failures[0][1])
        worker.stop()

    def test_shell_worker_rejects_selection_from_wrong_directory(self):
        from tabexplorer.shell_worker_host import ShellViewWorker

        worker = ShellViewWorker()
        worker._phase = 'ready'
        worker._current_url = 'file:///C:/work'
        with patch.object(worker, '_send'):
            request = worker.request_selection()
        with self.assertRaisesRegex(ValueError, 'stale'):
            worker._handle({'event': 'selected_paths', 'request': request,
                            'url': 'file:///C:/other', 'paths': [r'C:\other\file']})
        worker.stop()

    def test_shell_worker_selects_item_without_using_cached_selection(self):
        from tabexplorer.shell_worker_host import ShellViewWorker

        worker = ShellViewWorker()
        worker._phase = 'ready'
        worker._current_url = 'file:///C:/work'
        received, failed = [], []
        worker.selection_received.connect(lambda *args: received.append(args))
        worker.selection_failed.connect(lambda *args: failed.append(args))
        with patch.object(worker, '_send') as send:
            request = worker.select_item('file.txt')
            send.assert_called_once_with(action='select', name='file.txt', request=request)
        worker._handle({'event': 'selection', 'request': request, 'selected': True,
                        'url': 'file:///C:/work', 'paths': [r'C:\work\file.txt']})
        self.assertEqual(received, [(request, [r'C:\work\file.txt'])])
        with patch.object(worker, '_send'):
            request = worker.select_item('missing.txt')
        worker._handle({'event': 'selection', 'request': request, 'selected': False,
                        'url': 'file:///C:/work', 'paths': []})
        self.assertEqual(failed[0][0], request)
        with self.assertRaises(ValueError):
            worker.select_item(r'..\unsafe.txt')
        worker.stop()

    def test_shell_worker_promotes_before_foreground_actions(self):
        from tabexplorer.shell_worker_host import ShellViewWorker

        worker = ShellViewWorker()
        worker._phase = 'ready'
        worker._job = Mock()
        job = worker._job
        with patch.object(worker, '_send') as send:
            worker.promote()
        job.set_cpu_rate.assert_called_once_with(500)
        send.assert_called_once_with(action='foreground')
        self.assertEqual(worker._phase, 'promoting')
        with self.assertRaises(RuntimeError):
            worker.request_selection()
        worker._handle({'event': 'foreground'})
        self.assertTrue(worker._foreground)
        self.assertEqual(worker._phase, 'ready')
        worker.stop()

    def test_shell_worker_promotes_during_background_navigation(self):
        from tabexplorer.shell_worker_host import ShellViewWorker

        worker = ShellViewWorker()
        worker._phase = 'navigating'
        worker._target = (1, 100, 100, r'C:\work')
        worker._job = Mock()
        job = worker._job
        messages = []
        worker.message_received.connect(messages.append)
        with patch.object(worker, '_send') as send:
            worker.promote()
            worker.promote()
            job.set_cpu_rate.assert_called_once_with(500)
            send.assert_not_called()
            worker._handle({'event': 'navigated', 'request': 1, 'url': 'file:///C:/work'})
            send.assert_called_once_with(action='foreground')
            self.assertEqual(messages, [])
            worker._handle({'event': 'foreground'})
        self.assertEqual([message['event'] for message in messages], ['navigated', 'foreground'])
        self.assertEqual(worker._phase, 'ready')
        worker.stop()

    def test_tab_requests_fresh_selection_from_its_isolated_worker(self):
        from tabexplorer.explorer_tab import FileExplorerTab
        from tabexplorer.shell_worker_host import ShellViewWorker

        worker = ShellViewWorker()
        worker._phase = 'ready'
        worker._current_url = 'file:///C:/work'
        tab = types.SimpleNamespace(explorer=types.SimpleNamespace(_isolated_worker=worker),
                                    _get_selected_paths=Mock())
        success, error = Mock(), Mock()
        with patch.object(worker, '_send'):
            FileExplorerTab.request_selected_paths(tab, success, error)
        worker._handle({'event': 'selected_paths', 'request': 2,
                        'url': 'file:///C:/work', 'paths': [r'C:\work\file.txt']})
        success.assert_called_once_with([r'C:\work\file.txt'])
        error.assert_not_called()
        tab._get_selected_paths.assert_not_called()
        worker.stop()

    def test_quick_copy_ignores_stale_async_selection(self):
        from tabexplorer.mainwindow import MainWindow

        with tempfile.TemporaryDirectory() as directory:
            file = Path(directory) / 'item.txt'
            file.write_text('fixture', encoding='utf-8')
            callbacks = []
            tab = types.SimpleNamespace(
                current_path=directory, _navigation_request_id=1,
                _get_selected_paths=Mock(),
                request_selected_paths=lambda success, error: callbacks.append((success, error)))
            host = types.SimpleNamespace(config={}, get_active_pane=lambda: tab)
            with patch('tabexplorer.mainwindow.show_toast') as toast:
                MainWindow.quick_copy_selected_items_for_background_paste(host)
                tab._navigation_request_id = 2
                callbacks.pop()[0]([str(file)])
                self.assertFalse(hasattr(host, '_quick_clipboard_paths'))
                self.assertIn('取消操作', toast.call_args.args[2])

                MainWindow.quick_copy_selected_items_for_background_paste(host)
                tab._shell_navigation_generation = 1
                callbacks.pop()[0]([str(file)])
                self.assertFalse(hasattr(host, '_quick_clipboard_paths'))

                MainWindow.quick_copy_selected_items_for_background_paste(host)
                tab._last_active_at = 1
                callbacks.pop()[0]([str(file)])
                self.assertFalse(hasattr(host, '_quick_clipboard_paths'))

                MainWindow.quick_copy_selected_items_for_background_paste(host)
                MainWindow.quick_copy_selected_items_for_background_paste(host)
                callbacks.pop(0)[0]([str(file)])
                self.assertFalse(hasattr(host, '_quick_clipboard_paths'))
                callbacks.pop(0)[0]([str(file)])
                self.assertEqual(host._quick_clipboard_paths, [str(file)])
                self.assertEqual(host._quick_clipboard_mode, 'copy')

    def test_tab_selection_request_preserves_local_behavior(self):
        from tabexplorer.explorer_tab import FileExplorerTab

        tab = types.SimpleNamespace(explorer=None, _get_selected_paths=Mock(return_value=[r'C:\file']))
        success, error = Mock(), Mock()
        FileExplorerTab.request_selected_paths(tab, success, error)
        success.assert_called_once_with([r'C:\file'])
        error.assert_not_called()

    def test_permanent_delete_requires_current_selection_and_confirmation(self):
        from tabexplorer.mainwindow import MainWindow

        callbacks = []
        tab = types.SimpleNamespace(
            current_path=r'C:\work', _navigation_request_id=1,
            request_selected_paths=lambda success, error: callbacks.append((success, error)),
            _run_file_batch_op=Mock())
        host = types.SimpleNamespace(get_active_pane=lambda: tab)
        with patch('tabexplorer.mainwindow.show_toast'), patch('tabexplorer.mainwindow.QTimer'), \
                patch('PyQt5.QtWidgets.QMessageBox') as dialog:
            dialog.Warning, dialog.Yes, dialog.No = 2, 1, 0
            dialog.ActionRole = 3
            box = dialog.return_value
            box.buttons.return_value = [Mock()]
            box.buttonRole.return_value = dialog.ActionRole
            box.exec_.return_value = 1
            MainWindow.permanently_delete_selected(host)
            tab._shell_navigation_generation = 1
            callbacks.pop()[0]([r'C:\work\old.txt'])
            dialog.assert_not_called()
            tab._run_file_batch_op.assert_not_called()

            MainWindow.permanently_delete_selected(host)
            callbacks.pop()[0]([r'C:\work\new.txt'])
            box.setDetailedText.assert_called_once_with(r'C:\work\new.txt')
            tab._run_file_batch_op.assert_called_once_with('permanent_delete', [r'C:\work\new.txt'])

    def test_advanced_delete_requires_separate_confirmation_for_the_same_selection(self):
        from PyQt5.QtWidgets import QMessageBox, QWidget
        from tabexplorer.mainwindow import MainWindow
        host = QWidget()
        self.addCleanup(host.deleteLater)
        tab = types.SimpleNamespace(_get_selected_paths=Mock(return_value=[r'C:\work\one.txt']),
                                    _run_file_batch_op=Mock())
        host.get_active_pane = lambda: tab
        host._guard_shortcuts_after_modal = Mock()

        def enable_force(box):
            self.assertFalse(box.checkBox().isChecked())
            box.checkBox().setChecked(True)
            return QMessageBox.Yes

        with patch.object(QMessageBox, 'exec_', enable_force), \
                patch.object(QMessageBox, 'warning', side_effect=[QMessageBox.No, QMessageBox.Yes]) as confirm:
            MainWindow.permanently_delete_selected(host)
            tab._run_file_batch_op.assert_not_called()
            MainWindow.permanently_delete_selected(host)
        self.assertEqual(confirm.call_args.args[-1], QMessageBox.No)
        tab._run_file_batch_op.assert_called_once_with('force_delete', [r'C:\work\one.txt'])

    def test_permanent_delete_dialog_localization_default_and_cancel(self):
        from PyQt5.QtCore import Qt
        from PyQt5.QtTest import QTest
        from PyQt5.QtWidgets import QMessageBox, QWidget
        from tabexplorer.mainwindow import MainWindow

        if self.app.platformName() == 'offscreen':
            self.skipTest('Qt offscreen plugin crashes when showing a message box with details')
        for language, yes, no, show, hide in (
                ('zh', '是', '否', '显示详情...', '隐藏详情...'),
                ('en', 'Yes', 'No', 'Show Details...', 'Hide Details...')):
            # 默认按钮为“否”：回车和 Esc 都不会删除，必须明确点击“是”
            for key, expected_result in ((Qt.Key_Return, QMessageBox.No), (Qt.Key_Escape, QMessageBox.No)):
                with self.subTest(language=language, key=key):
                    host = QWidget()
                    host.setAttribute(Qt.WA_DontShowOnScreen)
                    tab = types.SimpleNamespace(_run_file_batch_op=Mock())
                    host.get_active_pane = lambda: tab
                    snapshots = []

                    def execute(box):
                        box.setAttribute(Qt.WA_DontShowOnScreen)
                        box.show()
                        self.app.processEvents()
                        details = next(button for button in box.buttons()
                                       if box.buttonRole(button) == QMessageBox.ActionRole)
                        snapshots.append((box.button(QMessageBox.Yes).text(), box.button(QMessageBox.No).text(),
                                          details.text(), box.defaultButton(), box.focusWidget(),
                                          box.button(QMessageBox.Yes), box.detailedText()))
                        details.click()
                        self.app.processEvents()
                        snapshots.append(details.text())
                        details.click()
                        self.app.processEvents()
                        snapshots.append(details.text())
                        QTest.keyClick(box, key)
                        return box.result()

                    with patch('tabexplorer.i18n._app_language', language), \
                            patch('tabexplorer.mainwindow._request_live_tab_selection',
                                  side_effect=lambda _host, _tab, callback: callback([r'C:\work\file.txt'])), \
                            patch.object(QMessageBox, 'exec_', execute):
                        MainWindow.permanently_delete_selected(host)
                    actual_yes, actual_no, actual_show, default, focus, yes_button, path = snapshots[0]
                    self.assertEqual((actual_yes, actual_no, actual_show, snapshots[1], snapshots[2]),
                                     (yes, no, show, hide, show))
                    # 不可撤销操作默认选中“否”；用户主动聚焦“是”后回车才删除
                    self.assertIsNot(default, yes_button)
                    self.assertIsNot(focus, yes_button)
                    self.assertEqual(path, r'C:\work\file.txt')
                    if expected_result == QMessageBox.Yes:
                        tab._run_file_batch_op.assert_called_once_with('permanent_delete', [path])
                    else:
                        tab._run_file_batch_op.assert_not_called()
                    host.close()
                    host.deleteLater()

    def test_split_move_rejects_stale_destination(self):
        from tabexplorer.mainwindow import MainWindow

        with tempfile.TemporaryDirectory() as root:
            file = Path(root) / 'selected.txt'
            file.write_text('test', encoding='utf-8')
            callbacks = []
            source = types.SimpleNamespace(
                current_path=root, _get_selected_paths=Mock(), _run_file_batch_op=Mock(),
                request_selected_paths=lambda success, error: callbacks.append((success, error)))
            target = types.SimpleNamespace(current_path=str(Path(root) / 'destination'),
                                           _is_slow_path=lambda path: True)
            host = types.SimpleNamespace(get_active_pane=lambda: source,
                                         get_current_tab_widget=lambda: source,
                                         _get_split_pane=lambda: target)
            with patch('tabexplorer.mainwindow.show_toast'):
                MainWindow._transfer_selection_to_other_pane(host, 'move')
                target._shell_navigation_generation = 1
                callbacks.pop()[0]([str(file)])
                source._run_file_batch_op.assert_not_called()

                MainWindow._transfer_selection_to_other_pane(host, 'move')
                callbacks.pop()[0]([str(file)])
                source._run_file_batch_op.assert_called_once_with(
                    'move', [str(file)], target.current_path, conflict_actions={})

    def test_native_navigation_invalidates_selection_context(self):
        from tabexplorer.navigation import NavigationMixin

        tab = types.SimpleNamespace(
            current_path=r'C:\work', main_window=None, _navigating_programmatically=True,
            _normalize_local_path=lambda path: path,
            _is_mycomputer_shell_target=lambda path: False,
            _should_accept_nav_completion=Mock(return_value=True),
            _clear_async_nav_lock=Mock(), _on_navigation_succeeded=Mock(),
            _force_details_view_for_local_path=Mock(), _install_listview_dblclick_hook=Mock(),
            update_tab_title=Mock(), _schedule_status_update=Mock(), _clear_shell_item_activation=Mock())
        with patch('tabexplorer.navigation.QTimer.singleShot'):
            NavigationMixin._on_shell_navigate_complete(tab, None, 'file:///C:/other')
            NavigationMixin._on_shell_navigate_complete(tab, None, 'file:///C:/work')
            self.assertEqual(tab.current_path, r'C:\work')
            self.assertEqual(tab._shell_navigation_generation, 2)
            tab._should_accept_nav_completion.return_value = False
            NavigationMixin._on_shell_navigate_complete(tab, None, 'file:///C:/rejected')
            self.assertEqual(tab._shell_navigation_generation, 2)

    def test_async_preview_requires_file_view_focus_when_selection_arrives(self):
        from tabexplorer.mainwindow import MainWindow

        callbacks = []
        tab = types.SimpleNamespace(
            current_path=r'C:\work', _get_selected_paths=Mock(),
            request_selected_paths=lambda success, error: callbacks.append((success, error)))
        host = types.SimpleNamespace(get_active_pane=lambda: tab, config={}, _last_typing_key_at=0)
        with patch('tabexplorer.mainwindow.file_view_has_focus', side_effect=[True, False, True, True]), \
                patch('tabexplorer.mainwindow.subprocess.Popen') as launch:
            MainWindow._preview_selection(host)
            callbacks.pop()[0]([r'C:\work\file.txt'])
            launch.assert_not_called()
            MainWindow._preview_selection(host)
            callbacks.pop()[0]([r'C:\work\file.txt'])
            self.assertIn(r'C:\work\file.txt', launch.call_args.args[0])

    def test_shell_worker_fails_when_ipc_server_does_not_exist(self):
        import subprocess
        import uuid
        from tabexplorer.shell_worker_job import ShellWorkerJob

        entry = str(Path(__file__).resolve().parent.parent / 'TabEx.py')
        server = 'TabExShellWorker-' + uuid.uuid4().hex
        # This checks IPC failure handling, not the separate background CPU cap.
        with ShellWorkerJob(cpu_rate=10000) as job:
            environment = os.environ.copy()
            environment['TABEX_DEBUG_MODE'] = '1'
            result = subprocess.run(
                [sys.executable, entry, '--shell-worker', job.name, server, str(os.getpid())],
                capture_output=True, timeout=60, env=environment)
        self.assertNotEqual(result.returncode, 0)
        self.assertIn(b'Shell worker IPC error', result.stderr)

    def test_shell_accelerator_preserves_message_and_releases_view(self):
        import ctypes
        import ctypes.wintypes
        from tabexplorer.shell_operations import translate_ieb_accelerator

        calls = []
        result = [0]
        translate_type = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.c_void_p)
        release_type = ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)

        @translate_type
        def translate(_this, pointer):
            message = ctypes.cast(pointer, ctypes.POINTER(ctypes.wintypes.MSG)).contents
            calls.append((message.hWnd, message.message, message.wParam,
                          message.lParam, message.time, message.pt.x, message.pt.y))
            return result[0]

        @release_type
        def release(_this):
            calls.append('released')
            return 0

        vtable = (ctypes.c_void_p * 6)()
        vtable[2] = ctypes.cast(release, ctypes.c_void_p).value
        vtable[5] = ctypes.cast(translate, ctypes.c_void_p).value

        class FakeView(ctypes.Structure):
            _fields_ = [('vtable', ctypes.POINTER(ctypes.c_void_p))]

        view = FakeView(ctypes.cast(vtable, ctypes.POINTER(ctypes.c_void_p)))
        browser = types.SimpleNamespace(GetCurrentView=lambda _iid: ctypes.addressof(view))
        message = types.SimpleNamespace(hwnd=123, message=0x100, wParam=67,
                                        lParam=42, time=17, pt_x=31, pt_y=47)
        self.assertTrue(translate_ieb_accelerator(browser, message))
        self.assertEqual(calls, [(123, 0x100, 67, 42, 17, 31, 47), 'released'])
        calls.clear()
        result[0] = 1
        self.assertFalse(translate_ieb_accelerator(browser, message))
        self.assertEqual(calls[-1], 'released')

    def test_progress_notifications_are_throttled(self):
        """密集文件进度通知被节流，跨过时间间隔后允许下一次通知。

        场景：模拟 1000 次通知发生在同一时刻，然后将时钟推进 0.2 秒。
        预期：总共只有两条 Qt 进度信号；用模拟时钟，不依赖实际执行速度。
        """
        worker = self.module.FileBatchOpWorker('copy', [])
        observed = []
        worker.progress.connect(lambda *values: observed.append(values))
        with patch.object(self.module.time, 'monotonic', return_value=100.0):
            for index in range(1000):
                worker._emit_progress(str(index))
        with patch.object(self.module.time, 'monotonic', return_value=100.2):
            worker._emit_progress('next')
        self.assertEqual(len(observed), 2)
        self.assertEqual(observed[-1][-1], 'next')

    def test_folder_checker_close_defers_running_thread_deletion(self):
        """关闭标签时目录检查仍阻塞：超时后不能删除仍运行的 QThread。

        模拟 wait 超时；预期请求停止，但不立即 deleteLater，也不保留标签父对象。
        避免直接销毁真实运行线程导致整个测试进程被 Qt 中止。
        """
        checker = Mock()
        checker.isRunning.return_value = True
        checker.wait.return_value = False
        self.addCleanup(self.module._retained_background_threads.discard, checker)
        tab = types.SimpleNamespace(folder_checker=checker)
        self.module.FileExplorerTab._release_folder_checker(tab, wait_ms=0)
        self.assertIsNone(tab.folder_checker)
        checker.stop.assert_called_once_with()
        checker.deleteLater.assert_not_called()
        checker.setParent.assert_called_once_with(None)

    def test_result_signal_does_not_end_folder_or_git_thread_lifetime(self):
        """目录/Git/PIDL 结果返回后线程仍可能运行，删除标签不能提前销毁工作线程。

        真实 QThread 发出结果后等待事件；删除父控件并处理延迟删除消息，
        再放行线程。预期结果与退出信号分离，线程最终退出并从保留集合移除。
        """
        from PyQt5 import sip
        from PyQt5.QtCore import QCoreApplication, QEvent
        from PyQt5.QtWidgets import QWidget
        for worker_class in (self.module.FolderSizeChecker, self.module.GitStatusWorker,
                     self.module._PidlResolver):
            with self.subTest(worker=worker_class.__name__):
                release = threading.Event()
                entered = threading.Event()
                observed = []
                owner = QWidget()
                if worker_class is self.module.FolderSizeChecker:
                    worker = worker_class('unused', owner)
                    payload = ('unused', 1, False)
                    result_signal = worker.completed
                elif worker_class is self.module.GitStatusWorker:
                    worker = worker_class('unused', 'unused', 'git', owner)
                    payload = ('unused', 'unused', 'clean')
                    result_signal = worker.completed
                else:
                    worker = worker_class('unused', 1, owner)
                    payload = ('unused', None, -1, 1)
                    result_signal = worker.resolved

                def run():
                    result_signal.emit(*payload)
                    entered.set()
                    release.wait(5)

                worker.run = run
                result_signal.connect(lambda *values: observed.append(values))
                worker.start()
                try:
                    self.assertTrue(entered.wait(3))
                    self.module._retain_thread_until_finished(worker)
                    owner.deleteLater()
                    QCoreApplication.sendPostedEvents(None, QEvent.DeferredDelete)
                    self.app.processEvents()
                    self.assertTrue(sip.isdeleted(owner))
                    self.assertFalse(sip.isdeleted(worker))
                    self.assertTrue(worker.isRunning())
                    self.assertEqual(observed, [payload])
                    self.assertIn(worker, self.module._retained_background_threads)
                finally:
                    release.set()
                    if not sip.isdeleted(worker):
                        self.assertTrue(worker.wait(5000))
                    self.app.processEvents()
                    if not sip.isdeleted(owner):
                        owner.deleteLater()
                self.assertNotIn(worker, self.module._retained_background_threads)
                QCoreApplication.sendPostedEvents(None, QEvent.DeferredDelete)
                self.assertTrue(sip.isdeleted(worker))

    def test_parallel_submission_has_bounded_backlog(self):
        """批量复制不会一次性提交全部文件，待处理任务量受并发上限约束。

        场景：用模拟执行器接收 1000 个任务；只有调用 wait 时才让任务完成。
        预期：并发数为 2 时，待完成任务最多 4 个，所有任务最终处理一次。
        """
        from concurrent.futures import Future
        pending = []
        submitted = []
        peak = []

        class Executor:
            def __init__(self, max_workers, **kwargs):
                self.max_workers = max_workers

            def __enter__(self):
                return self

            def __exit__(self, *args):
                return False

            def submit(self, callback, task):
                future = Future()
                pending.append((future, callback, task))
                submitted.append(task)
                peak.append(len(pending))
                return future

        def complete_one(futures, **kwargs):
            future, callback, task = pending.pop(0)
            future.set_result(callback(task))
            return {future}, set(futures) - {future}

        worker = self.module.FileBatchOpWorker('copy', [], max_workers=2)
        with patch('concurrent.futures.ThreadPoolExecutor', Executor), \
                patch('concurrent.futures.wait', complete_one):
            errors = worker._run_parallel_file_tasks(iter(range(1000)), lambda task: task, str)
        self.assertEqual(errors, [])
        self.assertEqual(submitted, list(range(1000)))
        self.assertLessEqual(max(peak), 4)
        self.assertEqual(worker.done_units, 1000)

    def test_blocked_search_producer_exits_after_cancel(self):
        """真正等待满队列的生产线程，在收到取消后能够退出。

        场景：填满队列，用事件确认后台线程已经进入满队列等待，再取消。
        预期：线程在防挂死超时内退出并报告取消，旧消息没有被替换。
        """
        cancelled = threading.Event()
        result_queue = self.module._SearchResultQueue(cancelled)
        result_queue.maxsize = 1
        result_queue.put('first')
        waiting = threading.Event()
        outcomes = []
        original_wait = result_queue.not_full.wait

        def observe_wait(timeout=None):
            waiting.set()
            return original_wait(timeout)

        def produce():
            try:
                result_queue.put('second')
            except self.module._SearchCancelled:
                outcomes.append('cancelled')

        producer = threading.Thread(target=produce, daemon=True)
        with patch.object(result_queue.not_full, 'wait', side_effect=observe_wait):
            producer.start()
            try:
                self.assertTrue(waiting.wait(3), '生产者没有进入满队列等待')
            finally:
                cancelled.set()
                producer.join(3)
        self.assertFalse(producer.is_alive())
        self.assertEqual(outcomes, ['cancelled'])
        self.assertEqual(result_queue.get_nowait(), 'first')

    def test_search_cache_lru_bounds_memory_entries(self):
        """缓存容量达到上限时，只淘汰最久没有访问的记录。

        场景：容量设为 2，写入 first、second，访问 first 后再写 third。
        预期：保留 first 和 third；缓存值与时间戳都不残留 second。
        """
        cache = self.module.SearchCache(max_size=2)
        cache.put('first', [1])
        cache.put('second', [2])
        self.assertEqual(cache.get('first'), [1])
        cache.put('third', [3])
        self.assertIsNone(cache.get('second'))
        self.assertEqual(set(cache.cache), {'first', 'third'})
        self.assertEqual(set(cache._timestamps), {'first', 'third'})
        cache.clear()
        self.assertEqual(len(cache.cache), 0)
        self.assertEqual(len(cache._timestamps), 0)

    def test_network_and_local_worker_limits(self):
        """文件任务并发遵循默认值、网络盘降并发和显式设置。

        场景：分别创建本地默认、UNC 默认及手动指定并发数的工作线程对象。
        预期：本地默认 2，UNC 默认 1，显式并发不超过任务数；不访问网络盘。
        """
        local = self.module.FileBatchOpWorker('copy', [], r'C:\target')
        network = self.module.FileBatchOpWorker('copy', [], r'\\server\share')
        configured = self.module.FileBatchOpWorker('copy', [], max_workers=4)
        for count, expected in ((1, 1), (50, 2), (None, 2)):
            with self.subTest(count=count):
                self.assertEqual(local._get_io_workers(count), expected)
        self.assertEqual(network._get_io_workers(50), 1)
        self.assertEqual(configured._get_io_workers(2), 2)
        self.assertEqual(configured._get_io_workers(None), 4)

    def test_inflight_snapshot_does_not_schedule_duplicate_scan(self):
        """上一次目录扫描未返回时，连续轮询不重复提交后台任务。

        场景：模拟可见本地标签已有扫描任务，连续调用 50 次轮询。
        预期：线程池未被获取，也没有同步调用 isdir 或 scandir。
        """
        tab = types.SimpleNamespace(
            current_path=r'C:\test', _refresh_active=True, _snapshot_inflight=True,
            _selection_guard_active=lambda: False, _is_slow_path=lambda path: False)
        explorer_tab = sys.modules[self.module.FileExplorerTab._request_dir_snapshot.__module__]
        with patch.object(explorer_tab, '_snapshot_thread_pool') as pool, \
                patch.object(os, 'scandir') as scan, patch.object(os.path, 'isdir') as isdir:
            for _index in range(50):
                self.module.FileExplorerTab._poll_directory_changes(tab)
        pool.assert_not_called()
        scan.assert_not_called()
        isdir.assert_not_called()

    def test_background_tab_stops_refresh_timers(self):
        """切到后台的标签停止目录轮询与路径同步定时器。

        场景：模拟四个正在运行的定时器，将标签设置为不活跃。
        预期：四个定时器均被停止，不执行目录扫描。
        """
        timer_names = ('refresh_timer', 'dir_poll_timer', '_keepalive_sync_timer',
                       '_path_sync_timer', '_path_sync_stop_timer')
        timers = {name: Mock(isActive=Mock(return_value=True)) for name in timer_names}
        tab = types.SimpleNamespace(current_path=r'C:\test', **timers)
        self.module.FileExplorerTab.set_refresh_active(tab, False)
        self.assertFalse(tab._refresh_active)
        for timer in timers.values():
            timer.stop.assert_called_once_with()

    def test_inactive_tab_keeps_pending_refresh_without_calling_shell(self):
        tab = types.SimpleNamespace(_refresh_active=False, _refresh_pending=True,
                                    explorer=Mock())
        self.module.FileExplorerTab.delayed_refresh(tab)
        self.assertTrue(tab._refresh_pending)
        tab.explorer.dynamicCall.assert_not_called()

    def test_navigation_and_show_do_not_force_overlay_refresh(self):
        from PyQt5.QtGui import QShowEvent
        from PyQt5.QtTest import QTest
        from tabexplorer import shellview
        widget = shellview.IExplorerBrowserWidget()
        widget._browser = object()
        try:
            with patch.object(widget, 'isVisible', return_value=True), \
                    patch.object(widget, '_refresh_shell_view', return_value=True) as refresh, \
                    patch.object(widget._git_overlay, 'schedule') as overlay, \
                    patch.object(widget, '_sync_tree_colors'), \
                    patch.object(widget, '_sync_browser_rect_if_stale'), \
                    patch.object(widget, 'update_gray_tint'):
                completed = Mock()
                widget.NavigateComplete2.connect(completed)
                widget._on_nav_complete(r'C:\work')
                widget.showEvent(QShowEvent())
                QTest.qWait(750)
                completed.assert_called_once()
                refresh.assert_not_called()
                self.assertGreaterEqual(overlay.call_count, 1)
                widget.dynamicCall('Refresh()')
                refresh.assert_called_once_with()
        finally:
            widget._browser = None
            widget.deleteLater()

    def test_git_overlay_waits_for_idle_and_never_uses_full_refresh(self):
        from tabexplorer import git_overlay, shellview
        widget = shellview.IExplorerBrowserWidget()
        widget._browser = object()
        widget._location_url = 'file:///C:/work'
        widget._nav_generation = 2
        overlay = widget._git_overlay
        path = widget._url_to_path(widget._location_url)
        try:
            with patch.object(git_overlay, '_PRELOADED', set()), \
                    patch.object(git_overlay, '_installed', return_value=True), \
                    patch.object(git_overlay, 'is_slow_path', return_value=False), \
                    patch.object(git_overlay, '_system_idle', return_value=False) as idle, \
                    patch.object(git_overlay, '_pool') as pool, \
                    patch.object(widget, 'isVisible', return_value=True), \
                    patch.object(widget, '_refresh_shell_view') as refresh, \
                    patch.object(overlay, '_redraw', return_value=True) as redraw:
                overlay.schedule(path)
                overlay.timer.stop()
                overlay._run_when_idle()
                pool.assert_not_called()
                redraw.assert_not_called()
                idle.return_value = True
                pool.return_value.tryStart.return_value = True
                overlay._run_when_idle()
                self.assertTrue(overlay.inflight)
                pool.return_value.tryStart.assert_called_once()
                overlay._done(path, 2, True, False)
                overlay.timer.stop()
                idle.return_value = False
                overlay._run_when_idle()
                redraw.assert_not_called()
                idle.return_value = True
                overlay._run_when_idle()
                redraw.assert_called_once_with()
                refresh.assert_not_called()
                self.assertEqual(overlay.path, '')
        finally:
            overlay.cancel()
            widget._browser = None
            widget.deleteLater()

    def test_git_overlay_cancels_stale_preload_and_retries_when_input_returns(self):
        from tabexplorer import git_overlay, shellview
        widget = shellview.IExplorerBrowserWidget()
        widget._browser = object()
        widget._location_url = 'file:///C:/work'
        widget._nav_generation = 2
        overlay = widget._git_overlay
        path = widget._url_to_path(widget._location_url)
        try:
            with patch.object(git_overlay, '_PRELOADED', set()), \
                    patch.object(git_overlay, '_installed', return_value=True), \
                    patch.object(git_overlay, 'is_slow_path', return_value=False), \
                    patch.object(git_overlay, '_system_idle', return_value=True), \
                    patch.object(git_overlay, '_pool') as pool, \
                    patch.object(widget, 'isVisible', return_value=True), \
                    patch.object(overlay, '_redraw') as redraw:
                pool.return_value.tryStart.return_value = True
                overlay.schedule(path)
                overlay.timer.stop()
                overlay._run_when_idle()
                overlay._done(path, 2, None, False)
                self.assertTrue(overlay.timer.isActive())
                self.assertFalse(overlay.ready)
                overlay.timer.stop()
                overlay._run_when_idle()
                token = overlay.cancelled
                overlay.cancel()
                self.assertTrue(token.is_set())
                overlay._done(path, 2, True, False)
                redraw.assert_not_called()
                self.assertFalse(git_overlay._PRELOADED)
        finally:
            overlay.cancel()
            widget._browser = None
            widget.deleteLater()

    def test_git_overlay_worker_restores_background_priority(self):
        from tabexplorer import git_overlay
        import pythoncom
        kernel = Mock()
        kernel.GetCurrentThread.return_value = 1
        kernel.SetThreadPriority.return_value = True
        signals = Mock()
        worker = git_overlay._Preload(r'C:\work', 3, threading.Event(), signals)
        with patch.object(git_overlay, '_input_idle', return_value=True), \
                patch.object(git_overlay.ctypes, 'WinDLL', return_value=kernel), \
                patch.object(git_overlay, '_preload', return_value=True), \
                patch.object(pythoncom, 'CoInitialize'), patch.object(pythoncom, 'CoUninitialize'):
            worker.run()
        self.assertEqual([call.args[1] for call in kernel.SetThreadPriority.call_args_list],
                         [0x00010000, 0x00020000])
        signals.done.emit.assert_called_once_with(r'C:\work', 3, True, False)

    def test_git_overlay_real_thread_completes_and_requests_redraw(self):
        from tabexplorer import git_overlay, shellview
        widget = shellview.IExplorerBrowserWidget()
        widget._browser = object()
        widget._location_url = 'file:///C:/work'
        widget._nav_generation = 2
        overlay = widget._git_overlay
        path = widget._url_to_path(widget._location_url)
        try:
            with patch.object(git_overlay, '_POOL', None), \
                    patch.object(git_overlay, '_PRELOADED', set()), \
                    patch.object(git_overlay, '_installed', return_value=True), \
                    patch.object(git_overlay, 'is_slow_path', return_value=False), \
                    patch.object(git_overlay, '_system_idle', return_value=True), \
                    patch.object(git_overlay, '_input_idle', return_value=True), \
                    patch.object(git_overlay, '_preload', return_value=True) as preload, \
                    patch.object(widget, 'isVisible', return_value=True), \
                    patch.object(overlay, '_redraw', return_value=True) as redraw:
                overlay.schedule(path)
                overlay.timer.stop()
                overlay._run_when_idle()
                self.assertTrue(git_overlay._POOL.waitForDone(5000))
                self.app.processEvents()
                preload.assert_called_once()
                self.assertTrue(overlay.ready)
                overlay.timer.stop()
                overlay._run_when_idle()
                redraw.assert_called_once_with()
        finally:
            overlay.cancel()
            widget._browser = None
            widget.deleteLater()

    def test_git_overlay_requires_idle_input_and_low_cpu(self):
        from tabexplorer import git_overlay
        with patch.object(git_overlay, '_input_idle', return_value=False) as input_idle, \
                patch.object(git_overlay, '_cpu_percent', side_effect=[None, 36, 35]) as cpu:
            self.assertFalse(git_overlay._system_idle())
            cpu.assert_not_called()
            input_idle.return_value = True
            self.assertFalse(git_overlay._system_idle())
            self.assertFalse(git_overlay._system_idle())
            self.assertTrue(git_overlay._system_idle())

    def test_git_overlay_input_tick_wrap_and_future_timestamp_are_safe(self):
        from tabexplorer import git_overlay
        user, kernel = Mock(), Mock()
        user.GetLastInputInfo.return_value = True
        last_tick = [100]

        def last_input(pointer):
            pointer._obj.dwTime = last_tick[0]
            return True

        user.GetLastInputInfo.side_effect = last_input
        with patch.object(git_overlay.ctypes, 'WinDLL', side_effect=[user, kernel] * 3):
            kernel.GetTickCount.return_value = 10
            self.assertFalse(git_overlay._input_idle())
            last_tick[0] = 0xFFFFF000
            kernel.GetTickCount.return_value = 2000
            self.assertTrue(git_overlay._input_idle())
            last_tick[0] = 100
            kernel.GetTickCount.return_value = 1000
            self.assertFalse(git_overlay._input_idle())

    def test_git_overlay_stops_scanning_when_input_resumes(self):
        from contextlib import nullcontext
        from tabexplorer import git_overlay
        shell, user = Mock(), Mock()
        shell.SHGetFileInfoW.return_value = 1
        entries = [types.SimpleNamespace(name='a.txt', path=r'C:\work\a.txt')]
        with patch.object(git_overlay.ctypes, 'WinDLL', side_effect=[shell, user]), \
                patch.object(git_overlay, '_input_idle', side_effect=[True, False]), \
                patch.object(git_overlay.os, 'scandir', return_value=nullcontext(iter(entries))):
            self.assertIsNone(git_overlay._preload(r'C:\work', threading.Event()))
        shell.SHGetFileInfoW.assert_called_once()

    def test_git_overlay_redraw_targets_shell_view_without_synchronous_update(self):
        from tabexplorer import git_overlay, shellview
        widget = shellview.IExplorerBrowserWidget()
        user = Mock()
        user.RedrawWindow.return_value = True

        def find(_parent, callback, _arg):
            callback(42, 0)
            return 0

        def name(_hwnd, buffer, _size):
            buffer.value = 'SHELLDLL_DefView'
            return len(buffer.value)

        user.EnumChildWindows.side_effect = find
        user.GetClassNameW.side_effect = name
        try:
            with patch.object(git_overlay.ctypes, 'WinDLL', return_value=user):
                self.assertTrue(widget._git_overlay._redraw())
            user.RedrawWindow.assert_called_once_with(42, None, None, 0x0081)
        finally:
            widget.deleteLater()

    def test_first_native_navigation_waits_for_tab_to_stay_visible(self):
        from PyQt5.QtGui import QShowEvent
        from PyQt5.QtTest import QTest
        from tabexplorer import shellview
        widget = shellview.IExplorerBrowserWidget()
        try:
            def initialize():
                widget._init_ok = True
                return True

            with patch.object(shellview, '_COMTYPES_AVAILABLE', True), \
                    patch.object(shellview, '_path_is_slow_for_shell', return_value=False), \
                    patch.object(widget, 'isVisible', return_value=True) as visible, \
                    patch.object(widget, '_ensure_browser', side_effect=initialize) as ensure, \
                    patch.object(widget, '_navigate_sync') as navigate, \
                    patch.object(widget, '_sync_browser_rect_if_stale'), \
                    patch.object(widget, 'update_gray_tint'):
                widget._navigate(r'C:\first')
                widget._navigate(r'C:\second')
                ensure.assert_not_called()
                self.assertEqual(widget._pending_path, r'C:\second')
                self.assertTrue(widget._pending_nav_timer.isActive())
                visible.return_value = False
                QTest.qWait(300)
                ensure.assert_not_called()
                visible.return_value = True
                widget.showEvent(QShowEvent())
                QTest.qWait(300)
                ensure.assert_called()
                navigate.assert_called_once_with(r'C:\second')
                self.assertIsNone(widget._pending_path)
        finally:
            widget.deleteLater()

    def test_stale_snapshot_never_refreshes_new_directory(self):
        """快速切换目录后，旧目录的后台结果不会刷新新目录。

        场景：当前目录已改为 new，收到 old 的快照，再收到 new 的相同和变化快照。
        预期：旧结果被丢弃，相同结果不刷新，只有当前目录变化时发起一次刷新。
        """
        tab = types.SimpleNamespace(current_path='new', _snapshot_inflight=True,
                                    _last_dir_snapshot=(1, 2), _request_refresh=Mock())
        callback = self.module.FileExplorerTab._on_dir_snapshot_ready
        callback(tab, 'old', (3, 4))
        self.assertEqual(tab._last_dir_snapshot, (1, 2))
        callback(tab, 'new', (1, 2))
        tab._request_refresh.assert_not_called()
        callback(tab, 'new', (3, 4))
        tab._request_refresh.assert_called_once_with(reason='poll')

    def test_watcher_storm_never_blindly_refreshes_active_view(self):
        """目录事件风暴不直接刷新活动视图，避免周期性清空多选。"""
        current_time = time.time() * 1000
        tab = types.SimpleNamespace(
            current_path=r'C:\test', _refresh_active=True,
            _watcher_storm_times=[current_time] * 5,
            _last_watcher_event={}, _watcher_debounce_ms=3000,
            refresh_timer=Mock(isActive=Mock(return_value=False)),
            _is_slow_path=lambda path: False,
            _poll_directory_changes=Mock(), _request_refresh=Mock())
        self.module.FileExplorerTab.on_directory_changed(tab, tab.current_path)
        tab._poll_directory_changes.assert_not_called()
        tab._request_refresh.assert_not_called()


class OptimizationTests(unittest.TestCase):
    """性能与交互优化：快捷键钩子、标签休眠、配置写盘、Explorer 监听和粘贴冲突，共 12 个用例。"""

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.module = app

    def test_poll_refresh_skips_redundant_directory_scan(self):
        """快照轮询刷新跳过重复扫描，手动刷新仍更新基线；无显式参数，返回 None。"""
        for reason, expected_scans in (('poll', 0), ('manual', 1)):
            with self.subTest(reason=reason):
                tab = types.SimpleNamespace(
                    current_path=r'C:\test',
                    _refresh_active=True,
                    _suppress_auto_refresh=False,
                    _selection_guard_active=lambda: False,
                    _watcher_storm_times=[],
                    _manual_refresh_frozen=False,
                    _refresh_pending=True,
                    _refresh_pending_reason=reason,
                    _last_refresh_ts_ms=0,
                    explorer=Mock(),
                    _poll_directory_changes=Mock(),
                    update_explorer_status=Mock(),
                )
                self.module.FileExplorerTab.delayed_refresh(tab)
                self.assertEqual(tab._poll_directory_changes.call_count, expected_scans)
                tab.explorer.dynamicCall.assert_called_once_with('Refresh()')

    def shortcut_host(self, hotkeys=None, count=5):
        tabs = Mock()
        tabs.count.return_value = count
        host = Mock()
        host.config = {'hotkeys': hotkeys or {}}
        host.get_active_group_tabwidget.return_value = tabs
        host._select_tab_by_number = lambda number: self.module.MainWindow._select_tab_by_number(host, number)
        return host, tabs

    def run_shortcut(self, host, vk, ctrl=False, shift=False, alt=False):
        return self.module.MainWindow._run_shortcut(host, vk, ctrl, shift, alt)

    def test_space_dispatches_to_preview_with_legacy_configuration(self):
        host = types.SimpleNamespace(
            config={'quicklook_enabled': True},
            _shortcut_gate=Mock(return_value=(False, True)),
            _run_shortcut=Mock(),
            _preview_selection=Mock(),
        )
        self.module.MainWindow._on_shortcut_key(host, 0x20, False, False, False)
        host._preview_selection.assert_called_once_with()
        host._run_shortcut.assert_not_called()

    def test_settings_hide_preview_for_legacy_configuration(self):
        from PyQt5.QtWidgets import QGroupBox
        dialog = self.module.SettingsDialog({'quicklook_enabled': True})
        self.addCleanup(dialog.deleteLater)
        self.assertNotIn('QuickLook 预览', [group.title() for group in dialog.findChildren(QGroupBox)])

    def test_settings_auto_height_survives_dialog_deletion(self):
        from PyQt5 import sip
        from PyQt5.QtTest import QTest

        live = self.module.SettingsDialog({})
        self.addCleanup(live.deleteLater)
        doomed = self.module.SettingsDialog({})
        sip.delete(doomed)
        QTest.qWait(20)
        self.assertLess(live.minimumHeight(), live.maximumHeight())
        self.assertLessEqual(live.height(), int(live.screen().availableGeometry().height() * 0.9))
        live.resize(live.width(), live.height() - 30)
        self.assertLess(live.height(), 620)

    def test_ctrl_number_switches_tab_in_active_group(self):
        """Ctrl+数字切换活动标签组的标签，Ctrl+9 到最后一个。

        场景：活动组有 5 个标签，依次按 Ctrl+3、Ctrl+9、Ctrl+7。
        预期：切到索引 2 和 4；超出标签数的 Ctrl+7 不切换。
        """
        host, tabs = self.shortcut_host()
        self.assertTrue(self.run_shortcut(host, 0x33, ctrl=True))
        self.assertTrue(self.run_shortcut(host, 0x39, ctrl=True))
        self.run_shortcut(host, 0x37, ctrl=True)
        self.assertEqual([call.args[0] for call in tabs.setCurrentIndex.call_args_list], [2, 4])

    def test_ctrl_number_respects_explorer_view_keys_and_settings(self):
        """Ctrl+Shift+数字留给 Explorer 视图切换，关闭设置后 Ctrl+数字不生效。"""
        host, tabs = self.shortcut_host()
        self.assertFalse(self.run_shortcut(host, 0x33, ctrl=True, shift=True))
        disabled, disabled_tabs = self.shortcut_host({'switch_tab_number': False})
        self.assertFalse(self.run_shortcut(disabled, 0x33, ctrl=True))
        tabs.setCurrentIndex.assert_not_called()
        disabled_tabs.setCurrentIndex.assert_not_called()

    def test_shortcut_modifiers_must_match(self):
        """Alt 组合不被 AltGr(Ctrl+Alt) 触发，F5 带 Ctrl 时交给 Explorer。"""
        host, _tabs = self.shortcut_host()
        self.assertTrue(self.run_shortcut(host, 0x56, alt=True))
        host.quick_paste_to_current_directory.assert_called_once_with()
        self.assertFalse(self.run_shortcut(host, 0x51, ctrl=True, alt=True))
        host.quick_cancel_background_file_operation.assert_not_called()
        self.assertTrue(self.run_shortcut(host, 0x74))
        self.assertFalse(self.run_shortcut(host, 0x74, ctrl=True))
        host.refresh_current_tab.assert_called_once_with()

    def test_keyboard_hook_thread_installs_and_stops(self):
        """键盘钩子在独立线程安装，停止后线程退出。不模拟真实按键。"""
        hook = self.module._ShortcutKeyHook()
        self.assertTrue(hook.start())
        thread = hook._thread
        hook.stop()
        self.assertFalse(thread.is_alive())

    def test_config_flush_compares_with_last_written_content(self):
        """配置未变化时不再读盘或写盘，变化后原子写入。

        场景：首次写入后在外部改动文件，再用相同配置写盘，最后修改配置。
        预期：相同配置不覆盖外部内容；配置变化后文件更新。
        """
        with tempfile.TemporaryDirectory() as directory:
            host = types.SimpleNamespace(config={'a': 1})
            path = Path(directory) / 'TabEx_config' / 'config.json'
            with patch_all('get_app_data_path', side_effect=lambda *parts: os.path.join(directory, *parts)):
                flush = self.module.MainWindow._flush_config_to_disk
                flush(host)
                self.assertIn('"a": 1', path.read_text(encoding='utf-8'))
                path.write_text('external', encoding='utf-8')
                flush(host)
                self.assertEqual(path.read_text(encoding='utf-8'), 'external')
                host.config['a'] = 2
                flush(host)
                self.assertIn('"a": 2', path.read_text(encoding='utf-8'))

    def test_browser_hibernate_keeps_path_for_rebuild(self):
        """休眠销毁 Shell 视图并记录待导航路径；未初始化的视图不处理。"""
        browser = types.SimpleNamespace(_init_ok=True, cleanup=Mock(), _pending_path=None)
        self.assertTrue(self.module.IExplorerBrowserWidget.hibernate(browser, 'C:\\work'))
        browser.cleanup.assert_called_once_with()
        self.assertEqual(browser._pending_path, 'C:\\work')
        idle = types.SimpleNamespace(_init_ok=False, cleanup=Mock())
        self.assertFalse(self.module.IExplorerBrowserWidget.hibernate(idle, 'C:\\work'))
        idle.cleanup.assert_not_called()

    def test_tab_hibernate_skips_busy_tabs(self):
        """有后台文件任务的标签不休眠，空闲后台标签休眠并标记状态。"""
        explorer = Mock(spec=self.module.IExplorerBrowserWidget)
        explorer._init_ok = True
        explorer.hibernate.return_value = True
        running = [object()]
        tab = types.SimpleNamespace(explorer=explorer, current_path='C:\\work', _refresh_active=False,
                                    isVisible=lambda: False, _running_file_tasks=lambda: running)
        hibernate = self.module.FileExplorerTab.hibernate_shell_view
        self.assertFalse(hibernate(tab))
        running.clear()
        self.assertTrue(hibernate(tab))
        self.assertTrue(tab._hibernated)
        explorer.hibernate.assert_called_once_with('C:\\work')

    def test_only_idle_background_tabs_hibernate(self):
        """只释放超过闲置时间的非当前标签；设置为 0 时关闭。

        场景：模拟时钟 10000 秒，三个标签分别闲置 31 分钟、5 分钟，以及闲置但为当前标签。
        """
        def tab(idle_minutes):
            return types.SimpleNamespace(_last_active_at=10000 - idle_minutes * 60,
                                         hibernate_shell_view=Mock(return_value=True))
        idle, recent, current = tab(31), tab(5), tab(60)
        stack = Mock()
        stack.currentWidget.return_value = current
        stack.count.return_value = 3
        stack.widget.side_effect = [idle, recent, current].__getitem__
        host = Mock()
        host.config = {'tab_hibernate_minutes': 30}
        host._all_groups.return_value = [(None, stack)]
        with patch.object(self.module.time, 'monotonic', return_value=10000), \
                patch_all('get_system_memory_status', return_value=(1000, 16000, 40)):
            self.assertEqual(self.module.MainWindow._hibernate_idle_tabs(host), 1)
            host.config['tab_hibernate_minutes'] = 0
            self.assertEqual(self.module.MainWindow._hibernate_idle_tabs(host), 0)
        idle.hibernate_shell_view.assert_called_once_with()
        recent.hibernate_shell_view.assert_not_called()
        current.hibernate_shell_view.assert_not_called()
        host._schedule_tab_labels.assert_called_once_with()

    def test_memory_pressure_hibernates_tabs_idle_for_a_few_minutes(self):
        """系统内存紧张时，闲置超过 3 分钟的后台标签提前休眠；闲置更短的仍保留。"""
        def tab(idle_minutes):
            return types.SimpleNamespace(_last_active_at=10000 - idle_minutes * 60,
                                         hibernate_shell_view=Mock(return_value=True))
        idle, fresh, current = tab(5), tab(1), tab(60)
        stack = Mock()
        stack.currentWidget.return_value = current
        stack.count.return_value = 3
        stack.widget.side_effect = [idle, fresh, current].__getitem__
        host = Mock()
        host.config = {'tab_hibernate_minutes': 30}
        host._all_groups.return_value = [(None, stack)]
        with patch.object(self.module.time, 'monotonic', return_value=10000), \
                patch_all('get_system_memory_status', return_value=(15000, 16000, 93)):
            self.assertEqual(self.module.MainWindow._hibernate_idle_tabs(host), 1)
        idle.hibernate_shell_view.assert_called_once_with()
        fresh.hibernate_shell_view.assert_not_called()

    def test_tab_tooltip_branch_matches_current_path(self):
        """标签提示只显示当前路径对应的 Git 分支，导航后旧分支不会残留。"""
        pane = types.SimpleNamespace(current_path='C:\\repo', _git_branch_info=('C:\\repo', 'main'))
        self.assertEqual(self.module._tab_git_branch(pane), 'main')
        pane.current_path = 'C:\\other'
        self.assertEqual(self.module._tab_git_branch(pane), '')

    def test_paste_conflict_skip_and_keep_both(self):
        """同名冲突可按项跳过或保留两者，跳过不覆盖且计入跳过数。

        场景：目标目录已有 a.txt 和 b.txt，来源 a 选跳过、b 选保留两者；同目录复制不算冲突。
        """
        with tempfile.TemporaryDirectory() as directory:
            source_dir, target_dir = Path(directory) / 'src', Path(directory) / 'dst'
            source_dir.mkdir()
            target_dir.mkdir()
            for name in ('a.txt', 'b.txt'):
                (source_dir / name).write_text('new', encoding='utf-8')
                (target_dir / name).write_text('old', encoding='utf-8')
            sources = [str(source_dir / 'a.txt'), str(source_dir / 'b.txt')]
            self.assertEqual(self.module._find_copy_conflicts(sources, str(target_dir)), sources)
            self.assertEqual(self.module._find_copy_conflicts(sources, str(source_dir)), [])
            worker = self.module.FileBatchOpWorker('copy', sources, str(target_dir))
            worker.conflict_actions = {sources[0]: 'skip', sources[1]: 'rename'}
            worker.run()
            self.assertEqual((worker.ok_count, worker.fail_count, worker.skipped_count), (1, 0, 1))
            self.assertEqual((target_dir / 'a.txt').read_text(encoding='utf-8'), 'old')
            self.assertEqual((target_dir / 'b.txt').read_text(encoding='utf-8'), 'old')
            self.assertEqual((target_dir / 'b - copy.txt').read_text(encoding='utf-8'), 'new')

    def test_conflict_dialog_applies_choice_to_all(self):
        """冲突对话框默认保留两者，“全部跳过”后所有项改为跳过。"""
        dialog = self.module.CopyConflictDialog(['C:\\a.txt', 'C:\\b.txt'], 'D:\\dst')
        self.addCleanup(dialog.deleteLater)
        self.assertEqual(set(dialog.actions().values()), {'rename'})
        dialog.set_all('skip')
        self.assertEqual(dialog.actions(), {'C:\\a.txt': 'skip', 'C:\\b.txt': 'skip'})

    def test_explorer_show_event_wait(self):
        """窗口显示事件到达时立即唤醒扫描，无事件时按超时返回。不打开真实 Explorer。"""
        host = types.SimpleNamespace(explorer_monitoring=True)
        window = self.module.MainWindow
        hook = window._create_explorer_show_hook(host)
        self.assertIsNotNone(hook)
        try:
            self.assertFalse(window._wait_explorer_show_event(host, hook, 0.05))
            hook['pending'].set()
            self.assertTrue(window._wait_explorer_show_event(host, hook, 5))
        finally:
            hook['user32'].UnhookWinEvent(hook['handle'])


class FakeWarmupExplorer(QObject):
    NavigateComplete2 = pyqtSignal(object, object)
    navigationFailed = pyqtSignal(str, int)

    def __init__(self):
        super().__init__()
        self.path = ''
        self.pending_path = ''
        self.start_result = True

    def warmup_pending_navigation(self, path):
        self.path = path
        self.pending_path = path
        return self.start_result

    def _url_to_path(self, _url):
        return self.path


class BackgroundWarmupTests(unittest.TestCase):
    """Actual-view warm-up: idle/resource gating, nearest-tab ordering and completion."""

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        memory_patcher = patch(
            'tabexplorer.shell_warmup.get_system_memory_status',
            return_value=(2048, 8192, 75),
        )
        memory_patcher.start()
        self.addCleanup(memory_patcher.stop)

    def make_warmup(self, enabled=True, panes=(), current=0):
        from tabexplorer.shell_warmup import ShellWarmup

        class Window(QObject):
            def __init__(self, config, groups):
                super().__init__()
                self.config = config
                self._groups = groups

            def _all_groups(self):
                return self._groups

            def isVisible(self):
                return True

        tabs = types.SimpleNamespace(currentIndex=lambda: current)
        stack = types.SimpleNamespace(count=lambda: len(panes), widget=lambda index: panes[index])
        window = Window({'background_warmup': enabled}, [(tabs, stack)])
        warmup = ShellWarmup(window)
        self.addCleanup(window.deleteLater)
        self.addCleanup(warmup.stop)
        return warmup

    @staticmethod
    def pane(path, shell=False):
        pane = types.SimpleNamespace(
            _deferred_nav=(path, shell), explorer=FakeWarmupExplorer(), visible=False)
        pane.isVisible = lambda: pane.visible

        def navigate_to(target, **_kwargs):
            pane._deferred_nav = None
            pane.explorer.pending_path = target

        pane.navigate_to = Mock(side_effect=navigate_to)
        return pane

    def test_setting_is_off_by_default_and_persisted_by_dialog(self):
        from tabexplorer.settings import SettingsDialog
        off = SettingsDialog({})
        on = SettingsDialog({'background_warmup': True})
        self.addCleanup(off.deleteLater)
        self.addCleanup(on.deleteLater)
        self.assertFalse(off.background_warmup_cb.isChecked())
        self.assertTrue(on.background_warmup_cb.isChecked())

    def test_apply_follows_setting(self):
        warmup = self.make_warmup(enabled=False)
        warmup.apply()
        self.assertFalse(warmup.running)
        warmup._window.config['background_warmup'] = True
        warmup.apply()
        self.assertTrue(warmup.running)
        warmup._window.config['background_warmup'] = False
        warmup.apply()
        self.assertFalse(warmup.running)

    def test_candidates_are_local_unopened_tabs_nearest_first(self):
        far, near, active = self.pane(r'C:\far'), self.pane(r'C:\near'), self.pane(r'C:\active')
        active.visible = True
        panes = [far, near, active,
                 self.pane('shell:Downloads', True), self.pane(r'\\server\share'),
                 types.SimpleNamespace(_deferred_nav=None), self.pane(r'C:\near')]
        warmup = self.make_warmup(panes=panes, current=2)
        with patch('tabexplorer.shell_warmup.is_slow_path', side_effect=lambda path: path.startswith('\\\\')):
            self.assertEqual(warmup.candidates(), [r'C:\near', r'C:\far'])
            warmup._attempted.add(warmup._key(r'C:\near'))
            self.assertEqual(warmup.candidates(), [r'C:\far'])

    def test_warmup_resizes_hidden_pane_and_activates_its_layout(self):
        from PyQt5.QtWidgets import QVBoxLayout, QWidget
        from tabexplorer.shell_warmup import ShellWarmup

        stack = QWidget()
        self.addCleanup(stack.deleteLater)
        stack.setFixedSize(800, 600)
        pane = QWidget(stack)
        view = QWidget(pane)
        layout = QVBoxLayout(pane)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.addWidget(view)
        pane.setGeometry(0, 0, 100, 30)
        layout.activate()
        self.assertEqual(view.size().width(), 100)

        ShellWarmup._prepare_pane_geometry(pane)

        self.assertEqual(pane.size(), stack.contentsRect().size())
        self.assertEqual(view.size(), stack.contentsRect().size())

    def test_shell_view_rect_sync_skips_unchanged_size(self):
        from tabexplorer.shellview import IExplorerBrowserWidget

        widget = IExplorerBrowserWidget()
        self.addCleanup(widget.deleteLater)
        widget._browser = Mock()
        rect = types.SimpleNamespace(left=0, top=0, right=100, bottom=30)
        with patch.object(widget, 'winId', return_value=123), \
                patch.object(widget, '_native_client_rect', return_value=rect):
            widget._sync_browser_rect()
            widget._sync_browser_rect()
            rect.right = 800
            rect.bottom = 600
            widget._sync_browser_rect()
        self.assertEqual(widget._browser.SetRect.call_count, 2)
        self.assertEqual(widget._applied_rect_size, (800, 600))

    def test_warms_actual_view_only_when_idle_and_waits_for_navigation(self):
        first, second = self.pane(r'C:\one'), self.pane(r'C:\two')
        warmup = self.make_warmup(panes=[first, second])
        with patch('tabexplorer.shell_warmup.is_slow_path', return_value=False), \
                patch('tabexplorer.shell_warmup.os.path.isdir', return_value=True), \
                patch('tabexplorer.shell_warmup._COMTYPES_AVAILABLE', True), \
                patch('tabexplorer.shell_warmup.IExplorerBrowserWidget', FakeWarmupExplorer):
            with patch('tabexplorer.shell_warmup._system_idle', return_value=False):
                warmup._tick()
            first.navigate_to.assert_not_called()
            with patch('tabexplorer.shell_warmup._system_idle', return_value=True):
                warmup._tick()
                warmup._tick()
            first.navigate_to.assert_called_once_with(
                r'C:\one', add_to_history=False, skip_async_check=True)
            self.assertIs(warmup._explorer, first.explorer)
            self.assertEqual(second.navigate_to.call_count, 0)
            first.explorer.NavigateComplete2.emit(None, 'file:///C:/one')
            self.assertIsNone(warmup._explorer)
            with patch('tabexplorer.shell_warmup._system_idle', return_value=True):
                warmup._tick()
            second.navigate_to.assert_called_once_with(
                r'C:\two', add_to_history=False, skip_async_check=True)

    def test_timeout_stops_monitoring_without_restarting_shell_navigation(self):
        pane = self.pane(r'C:\one')
        warmup = self.make_warmup(panes=[pane])
        with patch('tabexplorer.shell_warmup.is_slow_path', return_value=False), \
                patch('tabexplorer.shell_warmup.os.path.isdir', return_value=True), \
                patch('tabexplorer.shell_warmup._COMTYPES_AVAILABLE', True), \
                patch('tabexplorer.shell_warmup._system_idle', return_value=True), \
                patch('tabexplorer.shell_warmup.IExplorerBrowserWidget', FakeWarmupExplorer):
            warmup._tick()
            warmup._on_timeout()
            self.assertEqual(pane.explorer.pending_path, r'C:\one')
            self.assertIsNone(warmup._explorer)
            self.assertEqual(warmup.candidates(), [])
            warmup._tick()
            pane.navigate_to.assert_called_once()

    def test_defers_for_low_memory_and_resumes_when_headroom_returns(self):
        pane = self.pane(r'C:\one')
        warmup = self.make_warmup(panes=[pane])
        with patch('tabexplorer.shell_warmup.is_slow_path', return_value=False), \
                patch('tabexplorer.shell_warmup.os.path.isdir', return_value=True), \
                patch('tabexplorer.shell_warmup._COMTYPES_AVAILABLE', True), \
                patch('tabexplorer.shell_warmup._system_idle', return_value=True), \
                patch('tabexplorer.shell_warmup.IExplorerBrowserWidget', FakeWarmupExplorer), \
                patch('tabexplorer.shell_warmup.get_system_memory_status',
                      side_effect=[(7500, 8192, 92), (2048, 8192, 75)]):
            warmup._tick()
            pane.navigate_to.assert_not_called()
            self.assertEqual(warmup._attempted, set())
            warmup._tick()
            pane.navigate_to.assert_called_once_with(
                r'C:\one', add_to_history=False, skip_async_check=True)

    def test_failed_navigation_is_not_retried(self):
        pane = self.pane(r'C:\one')
        warmup = self.make_warmup(panes=[pane])
        with patch('tabexplorer.shell_warmup.is_slow_path', return_value=False), \
                patch('tabexplorer.shell_warmup.os.path.isdir', return_value=True), \
                patch('tabexplorer.shell_warmup._COMTYPES_AVAILABLE', True), \
                patch('tabexplorer.shell_warmup._system_idle', return_value=True), \
                patch('tabexplorer.shell_warmup.IExplorerBrowserWidget', FakeWarmupExplorer):
            warmup._tick()
            pane.explorer.navigationFailed.emit(r'C:\one', 0)
            self.assertEqual(warmup.candidates(), [])

    def test_actual_browser_warmup_preserves_pending_path_until_shell_completes(self):
        from tabexplorer.shellview import IExplorerBrowserWidget

        widget = IExplorerBrowserWidget()
        self.addCleanup(widget.deleteLater)
        path = r'C:\warm'
        widget._pending_path = path
        with patch.object(widget, '_ensure_browser', return_value=True), \
                patch.object(widget, '_navigate_sync') as navigate, \
                patch.object(widget._git_overlay, 'schedule'):
            self.assertTrue(widget.warmup_pending_navigation(path))
            navigate.assert_called_once_with(path)
            self.assertEqual(widget._pending_path, path)
            self.assertEqual(widget._warmup_path, path)
            widget._on_nav_complete(path)
            self.assertIsNone(widget._pending_path)
            self.assertIsNone(widget._warmup_path)

    def test_timed_out_inflight_warmup_is_reused_when_tab_is_shown(self):
        from PyQt5.QtGui import QShowEvent
        from tabexplorer import shellview

        widget = shellview.IExplorerBrowserWidget()
        self.addCleanup(widget.deleteLater)
        path = r'C:\warm'
        widget._pending_path = path
        pane = types.SimpleNamespace(_deferred_nav=(path, False), explorer=widget)
        pane.isVisible = lambda: False
        pane.navigate_to = Mock(side_effect=lambda *_args, **_kwargs:
                                setattr(pane, '_deferred_nav', None))
        warmup = self.make_warmup(panes=[pane])

        with patch.object(widget, '_ensure_browser', return_value=True), \
                patch.object(widget, '_navigate_sync') as navigate, \
                patch.object(widget._git_overlay, 'schedule'), \
                patch('tabexplorer.shell_warmup.is_slow_path', return_value=False), \
                patch('tabexplorer.shell_warmup.os.path.isdir', return_value=True), \
                patch('tabexplorer.shell_warmup._COMTYPES_AVAILABLE', True), \
                patch('tabexplorer.shell_warmup._system_idle', return_value=True), \
                patch('tabexplorer.shell_warmup.IExplorerBrowserWidget',
                      shellview.IExplorerBrowserWidget):
            warmup._tick()
            self.assertEqual(navigate.call_count, 1)
            self.assertEqual(widget._warmup_path, path)

            warmup._on_timeout()
            self.assertEqual(widget._warmup_path, path)
            self.assertEqual(widget._pending_path, path)

            with patch.object(widget, 'isVisible', return_value=True), \
                    patch.object(widget, 'update_gray_tint'), \
                    patch.object(widget, '_sync_browser_rect_if_stale'), \
                    patch.object(shellview.QTimer, 'singleShot'):
                widget.showEvent(QShowEvent())

            self.assertFalse(widget._pending_nav_timer.isActive())
            self.assertEqual(navigate.call_count, 1)

            with patch.object(widget, 'isVisible', return_value=True), \
                    patch.object(shellview.QTimer, 'singleShot'):
                widget._on_nav_complete(path)
            self.assertIsNone(widget._warmup_path)
            self.assertIsNone(widget._pending_path)

    def test_hidden_warmup_refreshes_shell_view_when_first_shown(self):
        from PyQt5.QtGui import QShowEvent
        from tabexplorer import shellview

        widget = shellview.IExplorerBrowserWidget()
        self.addCleanup(widget.deleteLater)
        widget._browser = object()
        widget._init_ok = True
        path = r'C:\warm'
        widget._pending_path = path
        callbacks = []
        with patch.object(widget, '_ensure_browser', return_value=True), \
                patch.object(widget, '_navigate_sync'), \
                patch.object(widget, 'isVisible', return_value=False), \
                patch.object(widget._git_overlay, 'schedule'):
            self.assertTrue(widget.warmup_pending_navigation(path))
            widget._on_nav_complete(path)
        self.assertEqual(widget._warmup_refresh_path, path)

        with patch.object(widget, 'isVisible', return_value=True), \
                patch.object(widget, 'update_gray_tint'), \
                patch.object(widget, '_sync_browser_rect_if_stale'), \
                patch.object(widget, '_refresh_shell_view', return_value=True) as refresh, \
                patch.object(shellview.QTimer, 'singleShot',
                             side_effect=lambda delay, callback: callbacks.append((delay, callback))), \
                patch.object(widget._git_overlay, 'schedule'):
            widget.showEvent(QShowEvent())
            refresh_callback = next(
                callback for delay, callback in callbacks
                if delay == 200 and callback.__name__ == '_refresh_after_warmup')
            refresh_callback()
            refresh.assert_called_once_with()
        self.assertIsNone(widget._warmup_refresh_path)

    def test_actual_browser_warmup_leaves_path_pending_when_host_is_not_ready(self):
        from tabexplorer.shellview import IExplorerBrowserWidget

        widget = IExplorerBrowserWidget()
        self.addCleanup(widget.deleteLater)
        path = r'C:\warm'
        widget._pending_path = path
        with patch.object(widget, '_ensure_browser', return_value=False), \
                patch.object(widget, '_navigate_sync') as navigate:
            self.assertFalse(widget.warmup_pending_navigation(path))
            navigate.assert_not_called()
            self.assertEqual(widget._pending_path, path)
            self.assertIsNone(widget._warmup_path)

    def test_running_worker_yields_only_to_real_activity(self):
        from tabexplorer.shell_worker_host import ShellViewWorker, _KEEP_RUNNING_CPU_PERCENT
        worker = ShellViewWorker()
        cancelled = Mock()
        worker.cancelled.connect(cancelled)
        with patch('tabexplorer.shell_worker_host._system_idle', return_value=True) as idle:
            worker._check_idle()
            idle.assert_called_once_with(_KEEP_RUNNING_CPU_PERCENT)
        cancelled.assert_not_called()
        with patch('tabexplorer.shell_worker_host._system_idle', return_value=False):
            worker._check_idle()
        cancelled.assert_called_once_with()
        self.assertGreater(_KEEP_RUNNING_CPU_PERCENT, 35.0)

    def test_retained_worker_processes_are_released_before_exit(self):
        import sys as system
        from PyQt5.QtCore import QProcess
        import tabexplorer.shell_worker_host as host

        process = QProcess()
        process.start(system.executable, ['-c', 'import time; time.sleep(60)'])
        self.assertTrue(process.waitForStarted(10000))
        pid = process.processId()
        host._retain_process(process)
        self.assertIn(process, host._RETAINED_PROCESSES)
        host.release_retained_processes()
        self.assertEqual(host._RETAINED_PROCESSES, set())
        import ctypes
        kernel = ctypes.WinDLL('kernel32', use_last_error=True)
        kernel.OpenProcess.restype = ctypes.c_void_p
        kernel.OpenProcess.argtypes = [ctypes.c_ulong, ctypes.c_int, ctypes.c_ulong]
        kernel.WaitForSingleObject.argtypes = [ctypes.c_void_p, ctypes.c_ulong]
        kernel.CloseHandle.argtypes = [ctypes.c_void_p]
        handle = kernel.OpenProcess(0x00100000, False, pid)  # SYNCHRONIZE
        if handle:
            try:
                self.assertEqual(kernel.WaitForSingleObject(handle, 5000), 0)  # WAIT_OBJECT_0: exited
            finally:
                kernel.CloseHandle(handle)

    def test_warms_all_eligible_folders_without_a_fixed_limit(self):
        panes = [self.pane(r'C:\folder{}'.format(index)) for index in range(5)]
        warmup = self.make_warmup(panes=panes)
        with patch('tabexplorer.shell_warmup.is_slow_path', return_value=False), \
                patch('tabexplorer.shell_warmup._system_idle', return_value=True), \
                patch('tabexplorer.shell_warmup.os.path.isdir', return_value=True), \
                patch('tabexplorer.shell_warmup._COMTYPES_AVAILABLE', True), \
                patch('tabexplorer.shell_warmup.IExplorerBrowserWidget', FakeWarmupExplorer):
            for index, pane in enumerate(panes):
                warmup._tick()
                pane.navigate_to.assert_called_once_with(
                    r'C:\folder{}'.format(index),
                    add_to_history=False,
                    skip_async_check=True,
                )
                pane.explorer.NavigateComplete2.emit(None, 'file:///C:/folder{}'.format(index))
            self.assertEqual(len(warmup._attempted), len(panes))
            self.assertEqual(warmup.candidates(), [])

    def test_stop_keeps_inflight_shell_navigation_available_for_the_tab(self):
        pane = self.pane(r'C:\one')
        warmup = self.make_warmup(panes=[pane])
        with patch('tabexplorer.shell_warmup.is_slow_path', return_value=False), \
                patch('tabexplorer.shell_warmup._system_idle', return_value=True), \
                patch('tabexplorer.shell_warmup.os.path.isdir', return_value=True), \
                patch('tabexplorer.shell_warmup._COMTYPES_AVAILABLE', True), \
                patch('tabexplorer.shell_warmup.IExplorerBrowserWidget', FakeWarmupExplorer):
            warmup._tick()
            warmup.stop()
            self.assertEqual(pane.explorer.pending_path, r'C:\one')
            self.assertEqual(warmup.candidates(), [])

    def test_pending_nav_timer_uses_low_latency_coalescing_interval(self):
        from PyQt5.QtGui import QShowEvent
        from tabexplorer import shellview
        widget = shellview.IExplorerBrowserWidget()
        self.addCleanup(widget.deleteLater)
        widget._pending_path = r'C:\fast'
        with patch.object(widget, 'isVisible', return_value=True), \
                patch.object(widget, '_sync_browser_rect_if_stale'), \
                patch.object(widget, 'update_gray_tint'):
            widget.showEvent(QShowEvent())
        self.assertTrue(widget._pending_nav_timer.isActive())
        self.assertLessEqual(widget._pending_nav_timer.interval(), 50)

    def test_local_navigation_starts_immediately_without_blocking_on_folder_checker(self):
        from tabexplorer.explorer_tab import FileExplorerTab
        with tempfile.TemporaryDirectory() as tmp:
            host = types.SimpleNamespace(
                _deferred_nav=None,
                _is_cleaning_up=False,
                _nav_in_progress=False,
                _nav_in_progress_path=None,
                _navigation_request_id=0,
                _pending_double_click_timers=[],
                folder_checker=None,
                explorer=types.SimpleNamespace(isVisible=lambda: True),
                _normalize_local_path=lambda p: os.path.normpath(p),
                _is_control_panel_path=lambda _p: False,
                _is_slow_path=lambda _p: False,
                _show_loading_indicator=Mock(),
                _perform_navigation=Mock(),
                _check_folder_size_async=Mock(side_effect=AssertionError('should not block local nav')),
            )
            FileExplorerTab.navigate_to(host, tmp)
            host._perform_navigation.assert_called_once_with(os.path.normpath(tmp), True)
            host._show_loading_indicator.assert_called_once()

            # 启动/隐藏标签页期间尚未显示 explorer 时，不应预启动 loading 定时器
            hidden_host = types.SimpleNamespace(**vars(host))
            hidden_host.explorer = types.SimpleNamespace(isVisible=lambda: False)
            hidden_host._show_loading_indicator = Mock()
            hidden_host._perform_navigation = Mock()
            FileExplorerTab.navigate_to(hidden_host, tmp)
            hidden_host._show_loading_indicator.assert_not_called()

    def test_clear_async_nav_lock_and_shell_completion_always_hide_loading_bar(self):
        from tabexplorer.explorer_tab import FileExplorerTab
        host = types.SimpleNamespace(
            _nav_in_progress=False,
            _hide_loading_indicator=Mock(),
            _expected_nav_path='shell:MyComputerFolder',
            _expected_nav_is_shell=True,
            _expected_nav_until=time.monotonic() + 3.0,
            _is_mycomputer_shell_target=lambda _u: False,
            _should_accept_nav_completion=lambda lp, url: FileExplorerTab._should_accept_nav_completion(host, lp, url),
            _clear_async_nav_lock=lambda: FileExplorerTab._clear_async_nav_lock(host),
            _on_navigation_succeeded=Mock(),
        )
        FileExplorerTab._clear_async_nav_lock(host)
        host._hide_loading_indicator.assert_called_once()
        host._hide_loading_indicator.reset_mock()
        FileExplorerTab._on_shell_navigate_complete(host, None, 'shell:MyComputerFolder')
        host._hide_loading_indicator.assert_called_once()
        host._on_navigation_succeeded.assert_called_once_with('shell:MyComputerFolder')

    def test_qss_conversion_caches_repeated_stylesheets(self):
        from tabexplorer import theme
        theme.set_theme('dark')
        theme._qss_cached.cache_clear()
        css = 'QLabel { color: #333333; background: @editor-bg; }'
        first = theme.qss(css)
        second = theme.qss(css)
        self.assertEqual(first, second)
        self.assertGreaterEqual(theme._qss_cached.cache_info().hits, 1)

    def test_tab_switch_skips_redundant_dir_snapshot_when_recently_watched(self):
        from tabexplorer.explorer_tab import FileExplorerTab
        with tempfile.TemporaryDirectory() as tmp:
            watcher = Mock()
            watcher.directories.return_value = [tmp]
            host = types.SimpleNamespace(
                _deferred_nav=None,
                _refresh_active=False,
                _last_active_at=0.0,
                _hibernated=False,
                current_path=tmp,
                file_watcher=watcher,
                _last_dir_snapshot=(1, 2, 3, 4),
                _last_snapshot_at=time.monotonic(),
                _is_slow_path=lambda _p: False,
                _poll_directory_changes=Mock(),
                _consume_pending_refresh=Mock(),
                _start_keepalive_sync=Mock(),
                dir_poll_timer=Mock(isActive=Mock(return_value=False)),
                _path_sync_timer=None,
            )
            FileExplorerTab.set_refresh_active(host, True)
            host._poll_directory_changes.assert_not_called()
            host._last_snapshot_at = time.monotonic() - 30.0
            FileExplorerTab.set_refresh_active(host, True)
            host._poll_directory_changes.assert_called_once()

    def test_find_git_executable_prefers_direct_mingw_binary_over_cmd_wrapper(self):
        from tabexplorer import system
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / 'cmd').mkdir()
            (root / 'mingw64' / 'bin').mkdir(parents=True)
            cmd_git = root / 'cmd' / 'git.exe'
            mingw_git = root / 'mingw64' / 'bin' / 'git.exe'
            cmd_git.write_bytes(b'wrapper')
            mingw_git.write_bytes(b'real')
            with patch.object(system, 'find_git_install_root', return_value=str(root)):
                self.assertEqual(os.path.normpath(system.find_git_executable()), os.path.normpath(str(mingw_git)))

    def test_git_status_command_kills_entire_process_tree_on_timeout(self):
        """超时后不仅结束包装进程，还通过 Job Object 终止整个子进程树，避免 git.exe 孤儿进程堆积。"""
        import subprocess
        from tabexplorer import workers
        env = workers._git_status_env()
        self.assertEqual(env['GIT_OPTIONAL_LOCKS'], '0')
        self.assertEqual(env['GIT_TERMINAL_PROMPT'], '0')
        self.assertEqual(env['GCM_INTERACTIVE'], 'Never')
        self.assertEqual(env['GIT_CONFIG_KEY_0'], 'core.fsmonitor')
        self.assertEqual(env['GIT_CONFIG_VALUE_0'], 'false')

        with tempfile.TemporaryDirectory() as tmp:
            pid_file = Path(tmp) / 'child.pid'
            ready_file = Path(tmp) / 'child.ready'
            child_code = (
                "import pathlib, time; "
                f"pathlib.Path({str(ready_file)!r}).write_text('ok'); "
                "time.sleep(30)"
            )
            parent_code = (
                "import pathlib, subprocess, sys, time; "
                f"p = subprocess.Popen([sys.executable, '-c', {child_code!r}]); "
                f"pathlib.Path({str(pid_file)!r}).write_text(str(p.pid)); "
                "time.sleep(30)"
            )
            assign = workers._assign_process_to_job
            started = []

            def assign_and_wait(job, pid):
                assigned = assign(job, pid)
                self.assertTrue(assigned, '无法将测试进程加入 Job Object')
                deadline = time.monotonic() + 20
                while not ready_file.exists() and time.monotonic() < deadline:
                    time.sleep(0.05)
                self.assertTrue(ready_file.exists(), '子进程启动超时')
                self.assertTrue(pid_file.exists(), '测试进程未记录子进程 PID')
                started.append(time.monotonic())
                return assigned

            with patch.object(workers, '_assign_process_to_job', side_effect=assign_and_wait):
                result, timed_out, cancelled = workers._run_git_status_command(
                    [sys.executable, '-c', parent_code], tmp, timeout_sec=0.8,
                )
            self.assertIsNone(result)
            self.assertTrue(timed_out)
            self.assertFalse(cancelled)
            self.assertEqual(len(started), 1, '未创建或分配 Job Object')
            self.assertLess(time.monotonic() - started[0], 3.0)
            import ctypes
            import ctypes.wintypes as wt
            child_pid = int(pid_file.read_text().strip())
            kernel = ctypes.WinDLL('kernel32', use_last_error=True)
            kernel.OpenProcess.argtypes = [wt.DWORD, wt.BOOL, wt.DWORD]
            kernel.OpenProcess.restype = wt.HANDLE
            kernel.WaitForSingleObject.argtypes = [wt.HANDLE, wt.DWORD]
            kernel.WaitForSingleObject.restype = wt.DWORD
            kernel.CloseHandle.argtypes = [wt.HANDLE]
            kernel.CloseHandle.restype = wt.BOOL
            handle = kernel.OpenProcess(0x00100000, False, child_pid)  # SYNCHRONIZE
            if handle:
                try:
                    self.assertEqual(kernel.WaitForSingleObject(handle, 2000), 0, '子进程未退出')
                finally:
                    kernel.CloseHandle(handle)
            else:
                self.assertEqual(ctypes.get_last_error(), 87, '无法打开子进程句柄')

    def test_git_status_deduplicates_repo_requests_skips_inactive_and_backs_off_on_timeout(self):
        from tabexplorer import explorer_tab
        from tabexplorer.explorer_tab import FileExplorerTab
        with tempfile.TemporaryDirectory() as tmp:
            repo = Path(tmp) / 'repo'
            sub_a = repo / 'a'
            sub_b = repo / 'b'
            (repo / '.git').mkdir(parents=True)
            sub_a.mkdir()
            sub_b.mkdir()
            explorer_tab._GIT_REPO_CACHE.clear()
            explorer_tab._GIT_REPO_INFLIGHT.clear()

            class FakeWorker:
                instances = []

                def __init__(self, dir_path, repo_root, git_exe, parent=None):
                    self.dir_path = dir_path
                    self.repo_root = repo_root
                    self.git_exe = git_exe
                    self.branch = 'main'
                    self.timed_out = False
                    self.cancelled = False
                    self.completed = types.SimpleNamespace(connect=Mock())
                    FakeWorker.instances.append(self)

                def start(self):
                    pass

                def isRunning(self):
                    return True

            def make_tab(path, active=True):
                tab = types.SimpleNamespace(
                    _is_cleaning_up=False,
                    _refresh_active=active,
                    _is_slow_path=lambda _p: False,
                    _git_status_pending_path=None,
                    _git_status_cache=None,
                    _git_branch_info=('', ''),
                    current_path=str(path),
                    main_window=None,
                    _on_git_status_finished=Mock(),
                    _find_git_root=lambda p: FileExplorerTab._find_git_root(None, p),
                )
                tab._apply_git_status_result = lambda dp, summary, branch='', ts_ms=None, t=tab: (
                    FileExplorerTab._apply_git_status_result(t, dp, summary, branch=branch, ts_ms=ts_ms)
                )
                return tab

            with patch.object(explorer_tab, 'GitStatusWorker', FakeWorker), \
                    patch.object(explorer_tab, '_retain_thread_until_finished'), \
                    patch.object(explorer_tab, 'find_git_executable', return_value='git.exe'):
                bg_tab = make_tab(sub_a, active=False)
                FileExplorerTab._request_git_status_async(bg_tab, str(sub_a))
                self.assertEqual(len(FakeWorker.instances), 0)

                tab1 = make_tab(sub_a, active=True)
                tab2 = make_tab(sub_b, active=True)
                FileExplorerTab._request_git_status_async(tab1, str(sub_a))
                FileExplorerTab._request_git_status_async(tab2, str(sub_b))
                # 同仓库两个标签/子目录只起一个 GitStatusWorker
                self.assertEqual(len(FakeWorker.instances), 1)

                w0 = FakeWorker.instances[0]
                w0.timed_out = True
                tab1.sender = lambda: w0
                FileExplorerTab._on_git_status_finished(tab1, str(sub_a), str(repo), None)
                self.assertIsNone(tab1._git_status_cache['result'])
                self.assertIsNone(tab2._git_status_cache['result'])

                # 超时退避期内（30s）不再重复拉起 git.exe
                FileExplorerTab._request_git_status_async(tab1, str(sub_a))
                self.assertEqual(len(FakeWorker.instances), 1)
                # 即使目录事件触发缓存失效，退避期仍保留
                FileExplorerTab._invalidate_git_repo_cache(tab1, str(sub_a))
                FileExplorerTab._request_git_status_async(tab1, str(sub_a))
                self.assertEqual(len(FakeWorker.instances), 1)


if __name__ == '__main__':
    unittest.main()
