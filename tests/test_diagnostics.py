"""崩溃诊断包：临时目录内验证隐私、保留、容量和导出，不触发真实崩溃。"""

from contextlib import ExitStack
import io
import json
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch
import zipfile

from app_modules import app, patch_all
from tabexplorer.diagnostics import Diagnostics, MAX_LOG_BYTES, redact


class DiagnosticsTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.diagnostics = Diagnostics(self.root / 'diagnostics', 'test-version')
        self.addCleanup(self.diagnostics.close)

    def test_redacts_paths_urls_credentials_and_email(self):
        """导出脱敏覆盖本地路径、UNC、URL、常见凭据字段及邮箱。"""
        for value, secret in (
                (r'path="C:\Users\someone\private.txt"', 'private.txt'),
                (r'path="\\server\private\file"', 'server'),
                ('https://user:pass@example.com/?token=hidden', 'hidden'),
                ('api_key="my secret"', 'my secret'),
                ('Authorization: Bearer abc123', 'abc123'),
                ('mail=someone@example.com', 'someone@example.com')):
            with self.subTest(value=value):
                self.assertNotIn(secret, redact(value))

    def test_bundle_allowlist_excludes_config_chat_and_unrelated_logs(self):
        """ZIP 仅含白名单诊断文件，排除配置、聊天、任意文件和非诊断日志行。"""
        (self.diagnostics.session / 'config.json').write_text('SECRET-CONFIG')
        (self.diagnostics.session / 'chat_history.json').write_text('SECRET-CHAT')
        debug = self.root / 'debug.log'
        debug.write_text('[AI] SECRET-PROMPT [ClosedTabs]\n[ClosedTabs] path="C:\\private\\file"\n', encoding='utf-8')
        self.diagnostics.record('qt_fatal', 'QThread: Destroyed while thread is still running')
        self.diagnostics.snapshot({'tabs': 3, 'tasks': [{'operation': 'copy', 'done': False}]})
        bundle = self.root / 'bundle.zip'
        self.diagnostics.export(bundle, debug)
        with zipfile.ZipFile(bundle) as archive:
            combined = '\n'.join(archive.read(name).decode('utf-8') for name in archive.namelist())
            for secret in ('SECRET-CONFIG', 'SECRET-CHAT', 'SECRET-PROMPT', 'private'):
                self.assertNotIn(secret, combined)
            self.assertIn('QThread: Destroyed', combined)
            self.assertIn('manifest.json', archive.namelist())
            self.assertIsNone(archive.testzip())

    def test_previous_session_survives_restart_and_export(self):
        """新会话不会覆盖旧会话错误，导出仍包含上次异常退出记录。"""
        self.diagnostics.record('qt_fatal', 'test-crash')
        self.diagnostics.mark('fatal')
        later = Diagnostics(self.root / 'diagnostics', 'next-version')
        self.addCleanup(later.close)
        bundle = self.root / 'restart.zip'
        later.export(bundle)
        with zipfile.ZipFile(bundle) as archive:
            state = json.loads(archive.read(f'sessions/{self.diagnostics.session.name}/session.json'))
            self.assertEqual(state['status'], 'fatal')

    def test_legacy_sessions_migrate_without_moving_live_instances(self):
        legacy = self.root / 'legacy'
        states = (
            {'status': 'closed', 'ended': '2026-10-30', 'pid': 123},
            {'status': 'fatal', 'pid': 456},
            {'status': 'running', 'pid': 789},
        )
        sources = []
        for index, state in enumerate(states):
            source = legacy / f'20261029-00000{index}-12345678'
            source.mkdir(parents=True)
            (source / 'session.json').write_text(json.dumps(state), encoding='utf-8')
            (source / 'fault.log').write_bytes(b'preserved stack\r\n')
            sources.append(source)
        with patch('tabexplorer.diagnostics._process_alive', side_effect=lambda pid: pid == 789):
            self.diagnostics.migrate_sessions([legacy])
        for source in sources[:2]:
            self.assertFalse(source.exists())
            self.assertEqual((self.diagnostics.directory / source.name / 'fault.log').read_bytes(),
                             b'preserved stack\r\n')
        self.assertTrue(sources[2].is_dir())
        self.assertFalse((self.diagnostics.directory / sources[2].name).exists())
        bundle = self.root / 'migrated.zip'
        self.diagnostics.export(bundle)
        with zipfile.ZipFile(bundle) as archive:
            self.assertIn(f'sessions/{sources[1].name}/fault.log', archive.namelist())

    def test_existing_migrated_session_does_not_overwrite_legacy_or_current_data(self):
        source = self.root / 'legacy' / '20261029-000000-12345678'
        target = self.diagnostics.directory / source.name
        source.mkdir(parents=True)
        target.mkdir()
        (source / 'fault.log').write_bytes(b'legacy')
        (target / 'fault.log').write_bytes(b'current')
        self.diagnostics.migrate_sessions([source.parent])
        self.assertEqual((source / 'fault.log').read_bytes(), b'legacy')
        self.assertEqual((target / 'fault.log').read_bytes(), b'current')

    def test_failed_migration_keeps_original_and_cleans_incomplete_copy(self):
        source = self.root / 'legacy' / '20261029-000000-12345678'
        source.mkdir(parents=True)
        (source / 'session.json').write_text('{"ended": "2026-10-30"}', encoding='utf-8')
        (source / 'fault.log').write_bytes(b'original')

        def partial_copy(_source, target, **_options):
            target.mkdir()
            (target / 'fault.log').write_bytes(b'partial')
            raise PermissionError('copy failed')

        with patch('shutil.copytree', side_effect=partial_copy), patch('sys.stderr', new_callable=io.StringIO) as stderr:
            self.diagnostics.migrate_sessions([source.parent])
        self.assertIn('copy failed', stderr.getvalue())
        self.assertEqual((source / 'fault.log').read_bytes(), b'original')
        self.assertFalse((self.diagnostics.directory / source.name).exists())
        self.assertEqual(list(self.diagnostics.directory.glob('.migrating-*')), [])
        self.assertIn('log_migration_failed', (self.diagnostics.session / 'events.jsonl').read_text())

    def test_exception_records_stack_without_message_or_source(self):
        """异常保留类型、函数和行号，但不记录可能含密钥的异常消息和源码行。"""
        try:
            raise ValueError('PRIVATE-TOKEN-123')
        except ValueError as error:
            self.diagnostics.exception('python_exception', type(error), error, error.__traceback__)
        content = (self.diagnostics.session / 'events.jsonl').read_text()
        self.assertIn('ValueError', content)
        self.assertNotIn('PRIVATE-TOKEN-123', content)
        self.assertEqual(self.diagnostics.state['status'], 'error')

    def test_log_rotation_is_bounded_and_export_missing_log_is_valid(self):
        """事件日志达到上限即轮转；调试日志缺失不阻止导出，清单记录缺失原因。"""
        events = self.diagnostics.session / 'events.jsonl'
        events.write_text('x' * (MAX_LOG_BYTES + 1))
        self.diagnostics.record('test', 'new')
        self.assertLess(events.stat().st_size, 1024)
        self.assertTrue((self.diagnostics.session / 'events.previous.jsonl').exists())
        bundle = self.root / 'missing.zip'
        self.diagnostics.export(bundle, self.root / 'absent.log')
        with zipfile.ZipFile(bundle) as archive:
            manifest = json.loads(archive.read('manifest.json'))
            self.assertIn('Debug log unavailable', manifest['warnings'])

    def test_resource_samples_rotate_separately_and_are_exported(self):
        """资源趋势单独轮转，不挤掉异常事件；路径同样脱敏，不可序列化的数据被忽略；导出包含当前及上一份趋势。"""
        resources = self.diagnostics.session / 'resources.jsonl'
        resources.write_text('x' * (MAX_LOG_BYTES + 1))
        self.diagnostics.record('qt_fatal', 'kept-event')
        self.diagnostics.sample({'rss_mb': 120.5, 'thread_names': r'C:\Users\someone\secret'})
        self.diagnostics.sample({'bad': object()})
        lines = resources.read_text(encoding='utf-8').splitlines()
        self.assertEqual(len(lines), 1)
        sample = json.loads(lines[0])
        self.assertEqual(sample['rss_mb'], 120.5)
        self.assertIn('time', sample)
        self.assertNotIn('someone', sample['thread_names'])
        bundle = self.root / 'resources.zip'
        self.diagnostics.export(bundle)
        prefix = f'sessions/{self.diagnostics.session.name}/'
        with zipfile.ZipFile(bundle) as archive:
            names = archive.namelist()
            self.assertIn('kept-event', archive.read(prefix + 'events.jsonl').decode('utf-8'))
        self.assertIn(prefix + 'resources.jsonl', names)
        self.assertIn(prefix + 'resources.previous.jsonl', names)

    def test_retention_prunes_old_inactive_sessions_but_keeps_live_process(self):
        """保留最近五次运行，不删除仍活跃的会话；旧异常退出记录也受容量限制。"""
        for index in range(8):
            session = self.diagnostics.directory / f'20200101-00000{index}-12345678'
            session.mkdir()
            (session / 'session.json').write_text(json.dumps({'status': 'running', 'pid': 123}))
        with patch('tabexplorer.diagnostics._process_alive', return_value=True):
            self.diagnostics._prune()
        self.assertEqual(len(list(self.diagnostics.directory.iterdir())), 9)
        with patch('tabexplorer.diagnostics._process_alive', return_value=False):
            self.diagnostics._prune()
        self.assertEqual(len(list(self.diagnostics.directory.iterdir())), 5)
        self.assertTrue(self.diagnostics.session.exists())

    def test_export_failure_preserves_existing_zip_and_removes_temporary(self):
        """ZIP 提交失败时不损坏已有诊断包，临时文件会清理。"""
        target = self.root / 'bundle.zip'
        target.write_bytes(b'old-bundle')
        with patch('tabexplorer.diagnostics.os.replace', side_effect=PermissionError('busy')):
            with self.assertRaises(PermissionError):
                self.diagnostics.export(target)
        self.assertEqual(target.read_bytes(), b'old-bundle')
        self.assertEqual(list(self.root.glob('.tabex-diagnostics-*')), [])

    def test_previous_debug_is_captured_before_original_is_overwritten(self):
        """启动前筛选旧调试日志，原文件被下一次启动覆盖后仍可导出上次致命错误。"""
        debug = self.root / 'debug.log'
        debug.write_text('Qt Message: QThread: Destroyed while thread is still running\n')
        self.diagnostics.capture_debug(debug)
        debug.write_text('new session')
        target = self.root / 'bundle.zip'
        self.diagnostics.export(target)
        with zipfile.ZipFile(target) as archive:
            name = f'sessions/{self.diagnostics.session.name}/previous-debug-filtered.log'
            self.assertIn(b'QThread: Destroyed', archive.read(name))

    def test_exception_hooks_chain_and_restore_without_recording_message(self):
        """主线程及 Python 线程异常钩子保留原处理器，退出时还原，不收集异常消息。"""
        import sys
        import threading
        from types import SimpleNamespace
        main_hook, thread_hook = Mock(), Mock()
        with patch.object(sys, 'excepthook', main_hook), \
                patch.object(threading, 'excepthook', thread_hook), \
                patch('tabexplorer.diagnostics.faulthandler.is_enabled', return_value=True):
            self.diagnostics.install()
            try:
                error = ValueError('HIDDEN-EXCEPTION-MESSAGE')
                sys.excepthook(ValueError, error, None)
                threading.excepthook(SimpleNamespace(exc_type=ValueError, exc_value=error, exc_traceback=None))
                main_hook.assert_called_once()
                thread_hook.assert_called_once()
            finally:
                self.diagnostics.close()
            self.assertIs(sys.excepthook, main_hook)
            self.assertIs(threading.excepthook, thread_hook)
        content = (self.diagnostics.session / 'events.jsonl').read_text()
        self.assertNotIn('HIDDEN-EXCEPTION-MESSAGE', content)

    def test_normal_exit_has_clean_marker(self):
        """正常退出有 closed 及结束时间，区分没有清理标记的异常或强制退出。"""
        self.diagnostics.close()
        state = json.loads((self.diagnostics.session / 'session.json').read_text())
        self.assertEqual(state['status'], 'closed')
        self.assertIn('ended', state)

    def test_real_thread_dump_is_exported_with_paths_redacted(self):
        """实际写入当前 Python 线程栈并导出，不触发崩溃且不改变全局故障处理器。"""
        path = self.diagnostics.session / 'fault.log'
        with path.open('wb') as target:
            self.diagnostics.fault_file = target
            try:
                self.diagnostics.dump_threads()
            finally:
                self.diagnostics.fault_file = None
        self.assertGreater(path.stat().st_size, 0)
        bundle = self.root / 'stack.zip'
        self.diagnostics.export(bundle)
        with zipfile.ZipFile(bundle) as archive:
            content = archive.read(f'sessions/{self.diagnostics.session.name}/fault.log').decode('utf-8')
        self.assertIn('test_real_thread_dump', content)
        self.assertNotIn(str(Path(__file__).resolve().parent), content)

    def test_hang_watchdog_dumps_stack_when_heartbeat_stops_and_close_cancels(self):
        """心跳停止超时后自动写入线程栈；心跳持续或关闭后不写入。"""
        import time
        path = self.diagnostics.session / 'fault.log'
        with path.open('ab', buffering=0) as target:
            self.diagnostics.fault_file = target
            try:
                self.diagnostics.heartbeat(0.2)
                self.diagnostics.heartbeat(0.5)
                # 验证“0.3 秒内未写入”属于否定断言，必须实际等待一段时间
                time.sleep(0.3)
                self.assertEqual(path.stat().st_size, 0)
                # 超时后应写入：轮询文件大小（最多 5 秒），避免固定等待受机器负载影响
                deadline = time.monotonic() + 5
                while path.stat().st_size == 0 and time.monotonic() < deadline:
                    time.sleep(0.02)
                self.assertGreater(path.stat().st_size, 0)
                # 栈分多次写入：等文件大小稳定后再记录，避免截到写入中途的大小
                size = -1
                while size != path.stat().st_size and time.monotonic() < deadline:
                    size = path.stat().st_size
                    time.sleep(0.05)
                size = path.stat().st_size
                self.diagnostics.heartbeat(0.2)
                self.diagnostics.close()
                # 验证关闭后不再写入同样是否定断言，需等待超过 0.2 秒的看门狗超时
                time.sleep(0.5)
                self.assertEqual(path.stat().st_size, size)
            finally:
                self.diagnostics.fault_file = None

    def test_file_context_menu_records_stages_and_uses_short_watchdog(self):
        """右键菜单记录同步阶段，并在恢复后重置全局看门狗。"""
        from types import SimpleNamespace
        from unittest.mock import call
        from PyQt5.QtCore import QPoint
        from tabexplorer import explorer_tab

        host = SimpleNamespace(_get_selected_paths=Mock(return_value=[r'C:\work\item']))
        diagnostics = Mock()
        with patch.object(explorer_tab._debuglog, '_diagnostics', diagnostics), \
                patch.object(explorer_tab._debuglog, '_diagnostic_event') as record, \
                patch.object(explorer_tab, 'QMenu'), \
                patch.object(explorer_tab.os.path, 'exists', return_value=True), \
                patch.object(explorer_tab.os.path, 'isfile', return_value=True), \
                patch.object(explorer_tab, 'exec_menu'):
            self.assertTrue(explorer_tab.FileExplorerTab.show_selected_item_context_menu(host, QPoint()))

        diagnostics.heartbeat.assert_has_calls([call(timeout=5), call()])
        stages = [entry.args[1].split()[0] for entry in record.call_args_list]
        self.assertEqual(stages, [
            'selection_paths_started',
            'selection_paths_finished',
            'selected_path_validation_started',
            'selected_path_validation_finished',
            'menu_exec_started',
            'menu_exec_finished',
        ])
        self.assertNotIn(r'C:\work\item', repr(record.call_args_list))

    def test_native_right_click_probe_records_two_second_event_loop_delay(self):
        from tabexplorer import explorer_tab

        now = [0.0]
        callbacks = []
        with patch.object(explorer_tab._debuglog, '_DEBUG_MODE', True), \
                patch.object(explorer_tab._debuglog, '_diagnostics', self.diagnostics), \
                patch.object(explorer_tab.time, 'perf_counter', side_effect=lambda: now[0]), \
                patch.object(explorer_tab.QTimer, 'singleShot',
                             side_effect=lambda interval, callback: callbacks.append((interval, callback))):
            explorer_tab._queue_native_context_probe('gesture_replay')
            self.assertFalse((self.diagnostics.session / 'events.jsonl').exists())
            self.assertEqual(callbacks[0][0], 0)
            now[0] = 0.05
            callbacks.pop(0)[1]()
            self.assertEqual(callbacks[0][0], 200)
            now[0] = 2.25
            callbacks.pop(0)[1]()
            now[0] = 5.2
            callbacks.pop(0)[1]()

        events = [json.loads(line) for line in
                  (self.diagnostics.session / 'events.jsonl').read_text(encoding='utf-8').splitlines()]
        self.assertIn('native_probe_started', events[0]['details'])
        self.assertIn('native_probe_delayed', events[1]['details'])
        self.assertIn('delay_ms=2000', events[1]['details'])
        self.assertIn('native_probe_finished', events[-1]['details'])
        self.assertTrue(all(event['kind'] == 'file_context_menu' for event in events))

    def test_new_native_right_click_supersedes_old_probe(self):
        from tabexplorer import explorer_tab

        callbacks = []
        with patch.object(explorer_tab._debuglog, '_DEBUG_MODE', True), \
                patch.object(explorer_tab._debuglog, '_diagnostics', self.diagnostics), \
                patch.object(explorer_tab.QTimer, 'singleShot',
                             side_effect=lambda interval, callback: callbacks.append(callback)):
            explorer_tab._queue_native_context_probe('gesture_replay')
            explorer_tab._queue_native_context_probe('native_passthrough')
            callbacks.pop(0)()
            self.assertFalse((self.diagnostics.session / 'events.jsonl').exists())
            callbacks.pop(0)()

        content = (self.diagnostics.session / 'events.jsonl').read_text(encoding='utf-8')
        self.assertIn('source=native_passthrough', content)
        self.assertNotIn('source=gesture_replay', content)

    @unittest.skipUnless(os.name == 'nt', 'Windows mouse hook')
    def test_native_right_click_hook_instruments_replay_and_passthrough(self):
        import ctypes
        from types import SimpleNamespace
        from unittest.mock import call
        from tabexplorer import explorer_tab

        class Point(ctypes.Structure):
            _fields_ = [('x', ctypes.c_long), ('y', ctypes.c_long)]

        class MouseInfo(ctypes.Structure):
            _fields_ = [('pt', Point), ('mouseData', ctypes.c_ulong),
                        ('flags', ctypes.c_ulong), ('time', ctypes.c_ulong),
                        ('dwExtraInfo', ctypes.c_size_t)]

        window = SimpleNamespace(
            config={'enable_mouse_gestures': True}, winId=lambda: 77,
            pane_at_global_pos=lambda x, y: object(),
            set_active_pane_from_global_pos=Mock(), _gesture_overlay=Mock())
        explorer = Mock(spec=explorer_tab.IExplorerBrowserWidget)
        explorer._init_ok = True
        tab = SimpleNamespace(explorer=explorer, main_window=window)
        user32 = ctypes.windll.user32
        info = MouseInfo(Point(10, 20), 0, 0, 0, 0)
        with patch.object(explorer_tab.FileExplorerTab, '_global_mouse_hook_handle', None), \
                patch.object(explorer_tab.FileExplorerTab, '_global_mouse_hook_cb', None), \
                patch.object(user32, 'SetWindowsHookExW', return_value=123), \
                patch.object(user32, 'GetForegroundWindow', return_value=77), \
                patch.object(user32, 'CallNextHookEx', return_value=0), \
                patch.object(explorer_tab, '_queue_native_context_probe') as probe, \
                patch.object(explorer_tab.QTimer, 'singleShot'):
            explorer_tab.FileExplorerTab._install_listview_dblclick_hook(tab)
            hook = explorer_tab.FileExplorerTab._global_mouse_hook_cb
            self.assertEqual(hook(0, 0x0204, ctypes.addressof(info)), 1)
            self.assertEqual(hook(0, 0x0205, ctypes.addressof(info)), 1)
            self.assertEqual(probe.call_args_list, [call('gesture_press'), call('gesture_replay')])

            probe.reset_mock()
            window.config['enable_mouse_gestures'] = False
            self.assertEqual(hook(0, 0x0204, ctypes.addressof(info)), 0)
            self.assertEqual(hook(0, 0x0205, ctypes.addressof(info)), 0)
            self.assertEqual(probe.call_args_list, [call('native_press'), call('native_passthrough')])

    @unittest.skipUnless(os.name == 'nt', 'Windows mouse hook')
    def test_native_doubleclick_hook_ignores_clicks_while_modal_dialog_is_active(self):
        import ctypes
        from types import SimpleNamespace
        from PyQt5.QtCore import QPoint, QRect, Qt
        from PyQt5.QtWidgets import QApplication, QDialog
        from tabexplorer import explorer_tab

        class Point(ctypes.Structure):
            _fields_ = [('x', ctypes.c_long), ('y', ctypes.c_long)]

        class MouseInfo(ctypes.Structure):
            _fields_ = [('pt', Point), ('mouseData', ctypes.c_ulong),
                        ('flags', ctypes.c_ulong), ('time', ctypes.c_ulong),
                        ('dwExtraInfo', ctypes.c_size_t)]

        self.qt_app = QApplication.instance() or QApplication([])
        modal = QDialog()
        modal.setWindowModality(Qt.ApplicationModal)
        modal.show()
        self.addCleanup(modal.close)
        self.qt_app.processEvents()
        self.assertIs(self.qt_app.activeModalWidget(), modal)

        explorer = Mock(spec=explorer_tab.IExplorerBrowserWidget)
        explorer._init_ok = True
        explorer.mapFromGlobal.return_value = QPoint(10, 20)
        explorer.rect.return_value = QRect(0, 0, 100, 100)
        tab = SimpleNamespace(
            explorer=explorer, path_bar=None, main_window=None, current_path=r'D:\test\TabEx_github',
            _is_mycomputer_shell_target=Mock(return_value=False), _find_syslistview_hwnd=Mock(return_value=None),
            _get_selected_count_safe=Mock(return_value=0), go_up=Mock(),
        )
        window = SimpleNamespace(
            config={'enable_mouse_gestures': False},
            get_active_pane=lambda: tab,
            set_active_pane_from_global_pos=Mock(),
        )
        tab.main_window = window
        info = MouseInfo(Point(10, 20), 0, 0, 100, 0)
        user32 = ctypes.windll.user32
        with patch.object(explorer_tab.FileExplorerTab, '_global_mouse_hook_handle', None), \
                patch.object(explorer_tab.FileExplorerTab, '_global_mouse_hook_cb', None), \
                patch.object(user32, 'SetWindowsHookExW', return_value=123), \
                patch.object(user32, 'GetDoubleClickTime', return_value=500), \
                patch.object(user32, 'CallNextHookEx', return_value=0), \
                patch.object(explorer_tab.QTimer, 'singleShot') as single_shot:
            explorer_tab.FileExplorerTab._install_listview_dblclick_hook(tab)
            hook = explorer_tab.FileExplorerTab._global_mouse_hook_cb
            hook(0, 0x0201, ctypes.addressof(info))
            info.time = 200
            hook(0, 0x0201, ctypes.addressof(info))
            single_shot.assert_not_called()

            modal.close()
            self.qt_app.processEvents()
            info.time = 300
            hook(0, 0x0201, ctypes.addressof(info))
            info.time = 400
            hook(0, 0x0201, ctypes.addressof(info))
            self.assertEqual(single_shot.call_count, 1)

            modal = QDialog()
            modal.setWindowModality(Qt.ApplicationModal)
            modal.show()
            self.addCleanup(modal.close)
            self.qt_app.processEvents()
            single_shot.call_args.args[1]()
            tab.go_up.assert_not_called()

    @unittest.skipUnless(os.name == 'nt', 'Windows mouse hook')
    def test_native_doubleclick_hook_ignores_overlapping_upper_windows_and_non_canvas_controls(self):
        """上层软件、非模态浮窗或表头/滚动条上的双击，即使落在本软件矩形范围内也不得触发退回上一级。"""
        import ctypes
        from types import SimpleNamespace
        from PyQt5.QtCore import QPoint, QRect
        from PyQt5.QtWidgets import QApplication
        from tabexplorer import explorer_tab

        class Point(ctypes.Structure):
            _fields_ = [('x', ctypes.c_long), ('y', ctypes.c_long)]

        class MouseInfo(ctypes.Structure):
            _fields_ = [('pt', Point), ('mouseData', ctypes.c_ulong),
                        ('flags', ctypes.c_ulong), ('time', ctypes.c_ulong),
                        ('dwExtraInfo', ctypes.c_size_t)]

        self.qt_app = QApplication.instance() or QApplication([])
        mw_hwnd, exp_hwnd, canvas_hwnd = 1001, 1002, 1003
        upper_app_root, upper_app_child = 2001, 2002
        header_hwnd = 1004

        explorer = Mock(spec=explorer_tab.IExplorerBrowserWidget)
        explorer._init_ok = True
        explorer.winId.return_value = exp_hwnd
        explorer.isVisible.return_value = True
        explorer.mapFromGlobal.return_value = QPoint(10, 20)
        explorer.rect.return_value = QRect(0, 0, 400, 400)
        tab = SimpleNamespace(
            explorer=explorer, path_bar=Mock(_in_edit=False, edit_mode=False),
            main_window=None, current_path=r'D:\test\TabEx_github',
            isVisible=lambda: True,
            _is_mycomputer_shell_target=Mock(return_value=False),
            _find_syslistview_hwnd=Mock(return_value=None),
            _get_selected_count_safe=Mock(return_value=0),
            go_up=Mock(),
        )
        window = SimpleNamespace(
            config={'enable_mouse_gestures': False},
            winId=lambda: mw_hwnd,
            isVisible=lambda: True,
            isMinimized=lambda: False,
            get_active_pane=lambda: tab,
            set_active_pane_from_global_pos=Mock(),
        )
        tab.main_window = window
        info = MouseInfo(Point(10, 20), 0, 0, 100, 0)
        user32 = ctypes.windll.user32

        hit_state = {'hwnd': upper_app_child, 'root': upper_app_root, 'fg': upper_app_root, 'cls': 'Chrome_RenderWidgetHostHWND'}

        def fake_wfp(_pt):
            return hit_state['hwnd']

        def fake_ga(_hwnd, _flag):
            return hit_state['root']

        def fake_is_child(parent, child):
            return int(parent) == exp_hwnd and int(child) in (canvas_hwnd, header_hwnd)

        def fake_cls(_hwnd, buf, _max):
            buf.value = hit_state['cls']
            return len(hit_state['cls'])

        with patch.object(explorer_tab.FileExplorerTab, '_global_mouse_hook_handle', None), \
                patch.object(explorer_tab.FileExplorerTab, '_global_mouse_hook_cb', None), \
                patch.object(user32, 'SetWindowsHookExW', return_value=123), \
                patch.object(user32, 'GetDoubleClickTime', return_value=500), \
                patch.object(user32, 'CallNextHookEx', return_value=0), \
                patch.object(user32, 'WindowFromPoint', side_effect=fake_wfp), \
                patch.object(user32, 'GetAncestor', side_effect=fake_ga), \
                patch.object(user32, 'IsChild', side_effect=fake_is_child), \
                patch.object(user32, 'GetClassNameW', side_effect=fake_cls), \
                patch.object(user32, 'GetForegroundWindow', side_effect=lambda: hit_state['fg']), \
                patch.object(explorer_tab.QTimer, 'singleShot') as single_shot:
            explorer_tab.FileExplorerTab._install_listview_dblclick_hook(tab)
            hook = explorer_tab.FileExplorerTab._global_mouse_hook_cb

            # 1) 上层软件覆盖在 TabEx 上方时的双击：既不切换面板，也不触发 go_up
            hook(0, 0x0201, ctypes.addressof(info))
            info.time = 200
            hook(0, 0x0201, ctypes.addressof(info))
            single_shot.assert_not_called()
            window.set_active_pane_from_global_pos.assert_not_called()

            # 2) 双击表头 SysHeader32 / 滚动条：不触发 go_up
            hit_state.update({'hwnd': header_hwnd, 'root': mw_hwnd, 'fg': mw_hwnd, 'cls': 'SysHeader32'})
            info.time = 800
            hook(0, 0x0201, ctypes.addressof(info))
            info.time = 900
            hook(0, 0x0201, ctypes.addressof(info))
            single_shot.assert_not_called()

            # 3) 真正命中前台 Explorer 空白画布，但 150ms 检查时窗口已失焦：取消 go_up
            hit_state.update({'hwnd': canvas_hwnd, 'root': mw_hwnd, 'fg': mw_hwnd, 'cls': 'DirectUIHWND'})
            info.time = 1500
            hook(0, 0x0201, ctypes.addressof(info))
            info.time = 1600
            hook(0, 0x0201, ctypes.addressof(info))
            self.assertEqual(single_shot.call_count, 1)
            hit_state['fg'] = upper_app_root
            single_shot.call_args.args[1]()
            tab.go_up.assert_not_called()

            # 4) 真正命中前台 Explorer 空白画布且保持前台：正常退回上一级
            single_shot.reset_mock()
            hit_state['fg'] = mw_hwnd
            info.time = 2200
            hook(0, 0x0201, ctypes.addressof(info))
            info.time = 2300
            hook(0, 0x0201, ctypes.addressof(info))
            self.assertEqual(single_shot.call_count, 1)
            single_shot.call_args.args[1]()
            tab.go_up.assert_called_once_with(force=True)

    def test_process_probe_recognizes_current_process(self):
        """进程存活检查识别当前进程及无效 PID，不终止任何进程。"""
        import os
        from tabexplorer.diagnostics import _process_alive
        self.assertTrue(_process_alive(os.getpid()))
        self.assertFalse(_process_alive(-1))

    def test_external_fault_handler_is_preserved(self):
        """外部调试器已启用 faulthandler 时不覆盖或关闭它，仍提供 Qt 显式栈记录。"""
        with patch('tabexplorer.diagnostics.faulthandler.is_enabled', return_value=True), \
                patch('tabexplorer.diagnostics.faulthandler.enable') as enable, \
                patch('tabexplorer.diagnostics.faulthandler.disable') as disable, \
                patch('tabexplorer.diagnostics.faulthandler.dump_traceback') as dump:
            self.diagnostics.install()
            try:
                self.assertEqual(self.diagnostics.state['native_fault_capture'], 'external-handler')
                self.diagnostics.dump_threads()
                dump.assert_called_once_with(file=self.diagnostics.fault_file, all_threads=True)
            finally:
                self.diagnostics.close()
            enable.assert_not_called()
            disable.assert_not_called()


class QtDiagnosticsTests(unittest.TestCase):
    """真实 Qt 线程与导出动作，使用精简窗口代替原生 Explorer，不改用户配置。"""

    @classmethod
    def setUpClass(cls):
        from PyQt5.QtWidgets import QApplication
        cls.app = QApplication.instance() or QApplication([])
        cls.module = app

    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.diagnostics = Diagnostics(self.root / 'diagnostics', self.module.APP_VERSION)
        self.addCleanup(self.diagnostics.close)
        debug_patch = patch_all('_DEBUG_MODE', True)
        debug_patch.start()
        self.addCleanup(debug_patch.stop)
        service_patch = patch_all('_diagnostics', self.diagnostics)
        service_patch.start()
        self.addCleanup(service_patch.stop)

    def test_native_right_click_probe_detects_real_qt_event_loop_stall(self):
        import time
        from PyQt5.QtCore import QEventLoop, QTimer
        from tabexplorer import explorer_tab

        loop = QEventLoop()
        with patch.object(explorer_tab._debuglog, '_diagnostics', self.diagnostics):
            explorer_tab._queue_native_context_probe('native_passthrough')
            QTimer.singleShot(50, lambda: time.sleep(2))
            QTimer.singleShot(2300, loop.quit)
            loop.exec_()
            explorer_tab._native_context_probe_generation += 1

        events = [json.loads(line) for line in
                  (self.diagnostics.session / 'events.jsonl').read_text(encoding='utf-8').splitlines()]
        delayed = [event for event in events if 'native_probe_delayed' in event['details']]
        self.assertTrue(delayed)
        delay_ms = int(delayed[0]['details'].split('delay_ms=')[1].split()[0])
        self.assertGreaterEqual(delay_ms, 1500)

    def host(self):
        from PyQt5.QtWidgets import QWidget, QMenu
        module = self.module

        class ExportHost(QWidget):
            export_diagnostics = module.MainWindow.export_diagnostics
            _diagnostic_export_finished = module.MainWindow._diagnostic_export_finished
            _capture_diagnostic_snapshot = module.MainWindow._capture_diagnostic_snapshot
            _close_blocked = module.MainWindow._close_blocked
            _all_groups = lambda self: []

        host = ExportHost()
        menu = QMenu(host)
        host.export_diagnostics_action = menu.addAction('Export', host.export_diagnostics)

        def cleanup():
            worker = getattr(host, '_diagnostic_export_worker', None)
            if worker is not None:
                self.assertTrue(worker.wait(5000))
                self.app.processEvents()
            host.close()
            host.deleteLater()

        self.addCleanup(cleanup)
        return host

    def pump_until(self, predicate):
        import time
        deadline = time.monotonic() + 5
        while not predicate() and time.monotonic() < deadline:
            self.app.processEvents()
        self.assertTrue(predicate())

    def test_shell_delete_logs_dispatch_without_changing_key_handling(self):
        import ctypes
        from types import SimpleNamespace
        from tabexplorer.shellview import _IEBKeyboardFilter

        key_filter = _IEBKeyboardFilter()
        key_filter._ieb_hwnds.add(1)
        key_filter._debug_first_key = False
        message = key_filter._MSG()
        message.hwnd = 1
        message.message = 0x0100
        message.wParam = 0x2e
        widget = SimpleNamespace(_browser=object())
        with patch.object(key_filter, '_is_ieb_descendant', return_value=True), \
                patch.object(key_filter, '_find_owner_widget', return_value=widget), \
                patch.object(key_filter, '_start_delete_probe') as probe, \
                patch('ctypes.windll.user32.GetKeyState', return_value=0), \
                patch('tabexplorer.shellview.translate_ieb_accelerator', return_value=True):
            self.assertEqual(key_filter.nativeEventFilter(b'windows_generic_MSG', ctypes.addressof(message)),
                             (True, 0))
        probe.assert_called_once_with(widget)
        events = [json.loads(line) for line in
                  (self.diagnostics.session / 'events.jsonl').read_text(encoding='utf-8').splitlines()]
        self.assertEqual([event['kind'] for event in events], ['shell_delete_start', 'shell_delete_return'])
        self.assertIn('stage=translated', events[-1]['details'])

    def test_plain_delete_is_redirected_but_shift_delete_stays_native(self):
        import ctypes
        from types import SimpleNamespace
        from tabexplorer.shellview import _IEBKeyboardFilter

        key_filter = _IEBKeyboardFilter()
        key_filter._ieb_hwnds.add(1)
        key_filter._debug_first_key = False
        message = key_filter._MSG()
        message.hwnd = 1
        message.message = 0x0100
        message.wParam = 0x2e
        tab = SimpleNamespace(recycle_selected_from_shell=Mock(return_value=True))
        widget = SimpleNamespace(_browser=object(), parentWidget=lambda: tab)
        with patch.object(key_filter, '_is_ieb_descendant', return_value=True), \
                patch.object(key_filter, '_find_owner_widget', return_value=widget), \
                patch.object(key_filter, '_start_delete_probe'), \
                patch('tabexplorer.preview.file_view_has_focus', return_value=True) as focus, \
                patch('ctypes.windll.user32.GetKeyState') as keys, \
                patch('tabexplorer.shellview.translate_ieb_accelerator', return_value=True) as translate:
            keys.return_value = 0
            self.assertEqual(key_filter.nativeEventFilter(b'windows_generic_MSG', ctypes.addressof(message)),
                             (True, 0))
            tab.recycle_selected_from_shell.assert_called_once()
            translate.assert_not_called()
            keys.side_effect = lambda vk: 0x8000 if vk == 0x10 else 0
            self.assertEqual(key_filter.nativeEventFilter(b'windows_generic_MSG', ctypes.addressof(message)),
                             (True, 0))
            translate.assert_called_once()
            tab.recycle_selected_from_shell.assert_called_once()
            keys.side_effect = None
            keys.return_value = 0
            focus.return_value = False
            self.assertEqual(key_filter.nativeEventFilter(b'windows_generic_MSG', ctypes.addressof(message)),
                             (True, 0))
            self.assertEqual(translate.call_count, 2)
            tab.recycle_selected_from_shell.assert_called_once()

    def test_recycle_selection_rejects_partial_or_virtual_items(self):
        from types import SimpleNamespace
        from tabexplorer.explorer_tab import FileExplorerTab

        tab = SimpleNamespace(current_path=r'C:\work', _get_ieb_selection_count=Mock(return_value=2),
                              _get_ieb_selected_paths=Mock(return_value=[r'C:\work\one']),
                              _run_file_batch_op=Mock())
        with patch('tabexplorer.explorer_tab.show_toast') as toast:
            self.assertTrue(FileExplorerTab.recycle_selected_from_shell(tab))
            toast.assert_called_once()
        tab._run_file_batch_op.assert_not_called()
        tab._get_ieb_selected_paths.return_value = [r'C:\work\one', r'C:\work\two']
        self.assertTrue(FileExplorerTab.recycle_selected_from_shell(tab))
        tab._run_file_batch_op.assert_called_once_with(
            'shell_delete', [r'C:\work\one', r'C:\work\two'])
        tab.current_path = 'shell:RecycleBinFolder'
        self.assertFalse(FileExplorerTab.recycle_selected_from_shell(tab))

    def test_recycle_starts_without_confirmation_and_keeps_busy_guard(self):
        from types import MethodType
        from PyQt5.QtWidgets import QMessageBox, QWidget
        from tabexplorer.explorer_tab import FileExplorerTab

        host = QWidget()
        self.addCleanup(host.deleteLater)
        host.current_path = r'C:\work'
        host._get_ieb_selection_count = Mock(return_value=1)
        host._get_ieb_selected_paths = Mock(return_value=[r'C:\work\item'])
        host._run_file_batch_op = MethodType(FileExplorerTab._run_file_batch_op, host)
        host.main_window = Mock(config={})
        panel = host.main_window.get_file_task_panel.return_value
        with patch.object(QMessageBox, 'open') as confirm, \
                patch('tabexplorer.explorer_tab.show_toast') as toast:
            self.assertTrue(FileExplorerTab.recycle_selected_from_shell(host))
            panel.start_task.assert_called_once_with(
                'shell_delete', [r'C:\work\item'], None, 0, tab=host, conflict_actions=None)
            confirm.assert_not_called()
            panel.start_task.reset_mock()
            toast.reset_mock()
            host._file_op_worker = Mock()
            host._file_op_worker.isRunning.return_value = True
            self.assertTrue(FileExplorerTab.recycle_selected_from_shell(host))
            panel.start_task.assert_not_called()
            toast.assert_called_once()

    def test_shell_delete_probe_records_enabled_state_and_stops(self):
        import ctypes
        from PyQt5.QtWidgets import QWidget
        from tabexplorer.shellview import _IEBKeyboardFilter

        window = QWidget()
        self.addCleanup(window.close)
        key_filter = _IEBKeyboardFilter()
        with patch('tabexplorer.shellview.time.monotonic', side_effect=[100, 105, 401]), \
                patch('tabexplorer.shellview._shell_file_operation_window_open', return_value=True):
            key_filter._start_delete_probe(window)
            timer = key_filter._delete_probe_timer
            timer.timeout.emit()
            window.setEnabled(False)
            enable_window = ctypes.windll.user32.EnableWindow
            enable_window.argtypes = [ctypes.wintypes.HWND, ctypes.wintypes.BOOL]
            enable_window(int(window.winId()), False)
            timer.timeout.emit()
        self.assertFalse(timer.isActive())
        self.assertIsNone(key_filter._delete_probe_timer)
        events = [json.loads(line) for line in
                  (self.diagnostics.session / 'events.jsonl').read_text(encoding='utf-8').splitlines()]
        self.assertEqual([event['kind'] for event in events], ['shell_delete_probe', 'shell_delete_probe'])
        self.assertIn('elapsed_seconds=5.0', events[0]['details'])
        self.assertIn('qt_window_enabled=True', events[0]['details'])
        self.assertIn('native_window_enabled=True', events[0]['details'])
        self.assertIn('operation_window_in_process=True', events[0]['details'])
        self.assertIn('qt_window_enabled=False', events[1]['details'])
        self.assertIn('native_window_enabled=False', events[1]['details'])

    def test_qt_fatal_is_not_recorded_with_debug_disabled(self):
        """关闭调试模式时不记录 Qt 致命错误或调用栈。"""
        from PyQt5.QtCore import QtFatalMsg
        with patch_all('_DEBUG_MODE', False), \
                patch.object(self.diagnostics, 'dump_threads') as dump:
            self.module.qt_message_handler(QtFatalMsg, None, 'QThread: Destroyed while thread is still running')
        dump.assert_not_called()
        self.assertEqual(self.diagnostics.state['status'], 'running')
        self.assertFalse((self.diagnostics.session / 'events.jsonl').exists())

    def test_qt_fatal_is_recorded_with_debug_enabled(self):
        """启用调试模式时记录 Qt 致命错误和调用栈；不向 Qt 发送真正 abort。"""
        from PyQt5.QtCore import QtFatalMsg
        with patch.object(self.diagnostics, 'dump_threads') as dump:
            self.module.qt_message_handler(QtFatalMsg, None, 'QThread: Destroyed while thread is still running')
        dump.assert_called_once()
        self.assertEqual(self.diagnostics.state['status'], 'fatal')
        self.assertIn('QThread: Destroyed', (self.diagnostics.session / 'events.jsonl').read_text())

    def test_cancel_export_creates_no_zip(self):
        """用户拒绝隐私确认或取消保存对话框时，不启动导出也不创建 ZIP。"""
        from PyQt5.QtWidgets import QFileDialog, QMessageBox
        host = self.host()
        with patch.object(QMessageBox, 'question', return_value=QMessageBox.No), \
                patch.object(QFileDialog, 'getSaveFileName') as choose:
            host.export_diagnostics_action.trigger()
        choose.assert_not_called()
        with patch.object(QMessageBox, 'question', return_value=QMessageBox.Yes), \
                patch.object(QFileDialog, 'getSaveFileName', return_value=('', '')):
            host.export_diagnostics_action.trigger()
        self.assertIsNone(getattr(host, '_diagnostic_export_worker', None))
        self.assertEqual(list(self.root.glob('*.zip')), [])

    def test_confirm_export_uses_background_thread_and_restores_action(self):
        """确认菜单导出后，真实后台线程生成 ZIP，界面保持响应且完成后恢复按钮。

        用事件暂停后台导出，确定关闭保护生效；保存路径及确认对话框由测试提供。
        """
        import threading
        from PyQt5.QtGui import QCloseEvent
        from PyQt5.QtWidgets import QFileDialog, QMessageBox
        host = self.host()
        target = self.root / 'support.zip'
        host.add_new_tab = Mock()
        entered, release = threading.Event(), threading.Event()
        original = self.diagnostics.export

        def export(*args):
            entered.set()
            if not release.wait(5):
                raise RuntimeError('test gate timeout')
            return original(*args)

        with patch.object(QMessageBox, 'question', return_value=QMessageBox.Yes), \
                patch.object(QFileDialog, 'getSaveFileName', return_value=(str(target), '')), \
                patch.object(QMessageBox, 'information') as information, \
                patch_all('show_toast') as toast, \
                patch.object(QMessageBox, 'warning') as warning, \
                patch.object(self.diagnostics, 'export', side_effect=export) as export_mock, \
                patch_all('_DEBUG_LOG_PATH', str(self.root / 'missing.log')):
            try:
                host.export_diagnostics_action.trigger()
                self.pump_until(entered.is_set)
                self.assertFalse(host.export_diagnostics_action.isEnabled())
                event = QCloseEvent()
                with patch_all('show_toast'):
                    self.module.MainWindow.closeEvent(host, event)
                self.assertFalse(event.isAccepted())
            finally:
                release.set()
                self.pump_until(lambda: getattr(host, '_diagnostic_export_worker', None) is None)
            self.assertTrue(host.export_diagnostics_action.isEnabled())
            information.assert_not_called()
            toast.assert_called_once()
            self.assertEqual(toast.call_args.kwargs['action_text'], self.module.tr('打开位置'))
            toast.call_args.kwargs['action']()
            host.add_new_tab.assert_called_once_with(str(self.root))
            warning.assert_not_called()
            export_mock.assert_called_once_with(str(target), str(self.root / 'missing.log'))
        with zipfile.ZipFile(target) as archive:
            self.assertIsNone(archive.testzip())
            snapshot = json.loads(archive.read(f'sessions/{self.diagnostics.session.name}/snapshot.json'))
            self.assertIn('python_threads', snapshot)
            self.assertIn('qt', snapshot)

    def test_export_failure_is_reported_and_can_retry(self):
        """后台写入失败向用户报错，恢复导出动作，不遗留运行中的线程引用。"""
        from PyQt5.QtWidgets import QFileDialog, QMessageBox
        host = self.host()
        with patch.object(QMessageBox, 'question', return_value=QMessageBox.Yes), \
                patch.object(QFileDialog, 'getSaveFileName', return_value=(str(self.root / 'out.zip'), '')), \
                patch.object(QMessageBox, 'warning') as warning, \
                patch.object(self.diagnostics, 'export', side_effect=PermissionError('test denied')):
            host.export_diagnostics_action.trigger()
            self.pump_until(lambda: host._diagnostic_export_worker is None)
            self.assertTrue(host.export_diagnostics_action.isEnabled())
            warning.assert_called_once()
            self.assertIn('PermissionError', warning.call_args.args[2])

    def test_snapshot_excludes_paths_and_error_details(self):
        """任务快照只记录计数、类别、进度，不收集源路径、目标路径和错误消息。"""
        from types import SimpleNamespace
        host = self.host()
        host._file_task_panel = SimpleNamespace(records=[{
            'op': 'copy', 'paths': [r'C:\private\secret.txt'], 'destination': r'C:\private',
            'errors': ['SECRET-CONTENT'], 'failed': [r'C:\private\secret.txt'],
            'done': True, 'worker': None,
        }])
        host._capture_diagnostic_snapshot()
        text = (self.diagnostics.session / 'snapshot.json').read_text()
        self.assertNotIn('private', text)
        self.assertNotIn('SECRET-CONTENT', text)
        self.assertEqual(json.loads(text)['tasks'][0]['failures'], 1)

    def test_resource_trend_is_sampled_at_most_once_per_interval(self):
        """资源趋势在首次快照时采样，间隔内不重复写入，满 10 分钟后再写；只记录计数，包括休眠标签数量。"""
        from PyQt5.QtWidgets import QStackedWidget, QWidget
        host = self.host()
        stack = QStackedWidget()
        self.addCleanup(stack.deleteLater)
        sleeping = QWidget()
        sleeping._hibernated = True
        stack.addWidget(QWidget())
        stack.addWidget(sleeping)
        host._all_groups = lambda: [(None, stack)]
        resources = self.diagnostics.session / 'resources.jsonl'
        host._capture_diagnostic_snapshot()
        host._capture_diagnostic_snapshot()
        self.assertEqual(len(resources.read_text(encoding='utf-8').splitlines()), 1)
        host._last_resource_sample -= self.module.RESOURCE_SAMPLE_INTERVAL_S
        host._capture_diagnostic_snapshot()
        lines = [json.loads(line) for line in resources.read_text(encoding='utf-8').splitlines()]
        self.assertEqual(len(lines), 2)
        self.assertEqual((lines[-1]['tabs'], lines[-1]['hibernated_tabs']), (2, 1))
        self.assertEqual(set(lines[-1]), {
            'rss_mb', 'commit_mb', 'handles', 'gdi_objects', 'user_objects',
            'python_threads', 'thread_names', 'tabs', 'hibernated_tabs',
            'running_background_threads', 'running_tasks', 'search_windows', 'toasts', 'time'})

    def test_packaged_mode_uses_executable_directory_and_records_mode(self):
        """模拟 frozen 标记确认 EXE 使用稳定日志目录，诊断注明打包模式；不代替实机打包测试。"""
        with patch.object(self.module.sys, 'frozen', True, create=True), \
                patch.object(self.module.sys, 'executable', str(self.root / 'TabEx.exe')):
            self.assertEqual(Path(self.module.get_app_log_path('TabEx_debug_latest.log')),
                             self.root / 'TabEx_logs' / 'TabEx_debug_latest.log')
            packaged = Diagnostics(self.root / 'packaged', self.module.APP_VERSION)
        self.addCleanup(packaged.close)
        self.assertTrue(packaged.state['frozen'])
        target = self.root / 'packaged.zip'
        packaged.export(target)
        with zipfile.ZipFile(target) as archive:
            state = json.loads(archive.read(f'sessions/{packaged.session.name}/session.json'))
            self.assertTrue(state['frozen'])


class LogDirectoryTests(unittest.TestCase):
    def setUp(self):
        from tabexplorer import debuglog
        self.debuglog = debuglog
        self.stack = ExitStack()
        self.addCleanup(self.stack.close)
        self.root = Path(self.stack.enter_context(tempfile.TemporaryDirectory()))
        self.stack.enter_context(patch.dict(os.environ, {
            'TABEX_DATA_DIR': str(self.root), 'LOCALAPPDATA': str(self.root / 'local')}))
        self.stack.enter_context(patch('tempfile.gettempdir', return_value=str(self.root / 'temp')))
        self.stack.enter_context(patch('tabexplorer.paths.get_app_base_dir', return_value=str(self.root)))
        self.stack.enter_context(patch.object(debuglog, '_DEBUG_MODE', True))
        self.stack.enter_context(patch.object(debuglog, '_diagnostics', None))
        self.stack.enter_context(patch.object(debuglog, '_DEBUG_LOG_PATH', str(self.root / 'TabEx_logs' / 'TabEx_debug_latest.log')))
        self.stack.enter_context(patch.object(debuglog, '_DEBUG_LOG_READY', False))
        self.stack.enter_context(patch.object(debuglog, '_DEBUG_LOG_ERROR', ''))
        self.addCleanup(self.close_diagnostics)

    def close_diagnostics(self):
        if self.debuglog._diagnostics is not None:
            self.debuglog._diagnostics.close()
            self.debuglog._diagnostics = None

    def test_disabled_debug_mode_creates_no_diagnostics_or_log_files(self):
        log_path = self.root / 'disabled' / 'TabEx_debug_latest.log'
        with patch.object(self.debuglog, '_DEBUG_MODE', False), \
                patch.object(self.debuglog, '_diagnostics', None), \
                patch.object(self.debuglog, '_DEBUG_LOG_PATH', str(log_path)), \
                patch.object(self.debuglog, '_DEBUG_LOG_READY', False):
            self.debuglog._start_diagnostics()
            self.debuglog._init_debug_log_file()
            self.debuglog._diagnostic_event('test_event', 'must not be written')
            self.debuglog.debug_print('[TabSwitch] must not be written')
            self.assertFalse(log_path.exists())
            self.assertFalse(log_path.parent.exists())

    def test_debug_mode_toggle_starts_and_stops_diagnostic_services(self):
        with patch.object(self.debuglog, '_DEBUG_MODE', False):
            self.debuglog.set_debug_mode(True)
            service = self.debuglog._diagnostics
            self.assertIsNotNone(service)
            self.assertTrue(self.debuglog._DEBUG_LOG_READY)
            self.assertTrue(Path(self.debuglog._DEBUG_LOG_PATH).is_file())
            self.debuglog.set_debug_mode(False)
            self.assertFalse(self.debuglog._DEBUG_MODE)
            self.assertFalse(self.debuglog._DEBUG_LOG_READY)
            self.assertIsNone(self.debuglog._diagnostics)
            self.assertEqual(service.state['status'], 'closed')

    def test_all_logs_share_directory_and_legacy_debug_is_captured_before_reset(self):
        original = self.root / 'TabEx_debug_latest.log'
        original.write_bytes(b'[ClosedTabs] previous-session\r\n')
        self.debuglog._start_diagnostics()
        service = self.debuglog._diagnostics
        self.assertEqual(service.directory, self.root / 'TabEx_logs' / 'diagnostics')
        debug = Path(self.debuglog._DEBUG_LOG_PATH)
        self.assertEqual(debug.parent, self.root / 'TabEx_logs')
        self.assertEqual(debug.read_bytes(), b'[ClosedTabs] previous-session\r\n')
        self.assertFalse(original.exists())
        self.debuglog._init_debug_log_file()
        self.debuglog._append_debug_log_line('[TabSwitch] current-session')
        self.assertIn('current-session', debug.read_text(encoding='utf-8'))
        bundle = self.root / 'bundle.zip'
        service.export(bundle, debug)
        with zipfile.ZipFile(bundle) as archive:
            previous = f'sessions/{service.session.name}/previous-debug-filtered.log'
            self.assertIn('previous-session', archive.read(previous).decode('utf-8'))
            self.assertIn('current-session', archive.read('debug-filtered.log').decode('utf-8'))
        self.assertEqual(list(self.root.glob('*.log')), [])
        self.assertTrue((service.session / 'fault.log').is_file())

    def test_existing_debug_log_takes_priority_without_deleting_old_root_log(self):
        original = self.root / 'TabEx_debug_latest.log'
        original.write_bytes(b'legacy')
        target = Path(self.debuglog._DEBUG_LOG_PATH)
        target.parent.mkdir()
        target.write_bytes(b'current')
        self.debuglog._start_diagnostics()
        self.assertEqual(original.read_bytes(), b'legacy')
        self.assertEqual(target.read_bytes(), b'current')

    def test_previous_log_directory_is_migrated(self):
        old = self.root / 'logs'
        old.mkdir()
        (old / 'TabEx_debug_latest.log').write_bytes(b'[ClosedTabs] old debug')
        session = old / 'diagnostics' / '20261029-000000-12345678'
        session.mkdir(parents=True)
        (session / 'session.json').write_text('{"ended": "2026-10-30"}', encoding='utf-8')
        (session / 'fault.log').write_bytes(b'old fault')
        self.debuglog._start_diagnostics()
        self.assertEqual(Path(self.debuglog._DEBUG_LOG_PATH).read_bytes(), b'[ClosedTabs] old debug')
        self.assertTrue((old / 'TabEx_debug_latest.log').exists())
        self.assertEqual((self.debuglog._diagnostics.directory / session.name / 'fault.log').read_bytes(),
                         b'old fault')

    def test_failed_debug_migration_preserves_original_and_reports_error(self):
        original = self.root / 'TabEx_debug_latest.log'
        original.write_bytes(b'[ClosedTabs] original')
        with patch('shutil.move', side_effect=PermissionError('locked')), \
                patch('sys.stderr', new_callable=io.StringIO) as stderr:
            self.debuglog._start_diagnostics()
        self.assertIn('locked', stderr.getvalue())
        self.assertEqual(original.read_bytes(), b'[ClosedTabs] original')
        captured = self.debuglog._diagnostics.session / 'previous-debug-filtered.log'
        self.assertIn('original', captured.read_text(encoding='utf-8'))

    def test_read_only_primary_falls_back_with_debug_and_diagnostics_together(self):
        for rejected, expected in ((1, self.root / 'local' / 'TabEx' / 'logs'),
                                   (2, self.root / 'temp' / 'TabEx' / 'logs')):
            with self.subTest(rejected=rejected):
                attempts = []

                def create(directory, version):
                    attempts.append(Path(directory))
                    if len(attempts) <= rejected:
                        raise PermissionError('denied')
                    return Diagnostics(directory, version)

                with patch.dict(os.environ, TABEX_DATA_DIR=''), \
                        patch('tabexplorer.diagnostics.Diagnostics', side_effect=create), \
                        patch('sys.stderr', new_callable=io.StringIO) as stderr:
                    self.debuglog._start_diagnostics()
                    self.debuglog._init_debug_log_file()
                self.assertIn('denied', stderr.getvalue())
                self.assertEqual(len(attempts), rejected + 1)
                self.assertEqual(self.debuglog._diagnostics.directory, expected / 'diagnostics')
                self.assertEqual(Path(self.debuglog._DEBUG_LOG_PATH), expected / 'TabEx_debug_latest.log')
                self.assertTrue(Path(self.debuglog._DEBUG_LOG_PATH).is_file())
                from tabexplorer.mainwindow import MainWindow
                host = Mock(_app_started_at=0)
                self.assertIn(str(expected), MainWindow.runtime_information(host))
                self.close_diagnostics()

    def test_all_unwritable_directories_disable_diagnostics_without_stopping_startup(self):
        with patch.dict(os.environ, TABEX_DATA_DIR=''), \
                patch('tabexplorer.diagnostics.Diagnostics', side_effect=PermissionError('denied')) as factory, \
                patch('sys.stderr', new_callable=io.StringIO) as stderr:
            self.debuglog._start_diagnostics()
        self.assertEqual(factory.call_count, 3)
        self.assertIsNone(self.debuglog._diagnostics)
        self.assertIn('diagnostics unavailable', stderr.getvalue())

    def test_data_override_never_migrates_or_falls_back_to_personal_logs(self):
        personal = self.root / 'local' / 'TabEx' / 'diagnostics' / '20261029-000000-12345678'
        personal.mkdir(parents=True)
        (personal / 'session.json').write_text('{"ended": "2026-10-30"}', encoding='utf-8')
        self.debuglog._start_diagnostics()
        self.assertTrue(personal.is_dir())
        self.assertFalse((self.debuglog._diagnostics.directory / personal.name).exists())
        self.close_diagnostics()
        with patch('tabexplorer.diagnostics.Diagnostics', side_effect=PermissionError('denied')) as factory, \
                patch('sys.stderr', new_callable=io.StringIO):
            self.debuglog._start_diagnostics()
        self.assertEqual(factory.call_count, 1)
        self.assertIsNone(self.debuglog._diagnostics)

    def test_normal_startup_migrates_inactive_user_data_sessions(self):
        personal = self.root / 'local' / 'TabEx' / 'diagnostics' / '20261029-000000-12345678'
        personal.mkdir(parents=True)
        (personal / 'session.json').write_text('{"ended": "2026-10-30"}', encoding='utf-8')
        (personal / 'fault.log').write_bytes(b'previous fault')
        with patch.dict(os.environ, TABEX_DATA_DIR=''):
            self.debuglog._start_diagnostics()
        self.assertFalse(personal.exists())
        migrated = self.debuglog._diagnostics.directory / personal.name / 'fault.log'
        self.assertEqual(migrated.read_bytes(), b'previous fault')

    def test_primary_directory_recovers_sessions_from_previous_fallback(self):
        fallback = self.root / 'temp' / 'TabEx' / 'logs' / 'diagnostics' / '20261029-000000-12345678'
        fallback.mkdir(parents=True)
        (fallback / 'session.json').write_text('{"ended": "2026-10-30"}', encoding='utf-8')
        (fallback / 'fault.log').write_bytes(b'fallback fault')
        with patch.dict(os.environ, TABEX_DATA_DIR=''):
            self.debuglog._start_diagnostics()
        self.assertFalse(fallback.exists())
        migrated = self.debuglog._diagnostics.directory / fallback.name / 'fault.log'
        self.assertEqual(migrated.read_bytes(), b'fallback fault')

    def test_log_initialization_failure_is_visible(self):
        with patch('os.makedirs', side_effect=PermissionError('denied')), \
                patch('sys.stderr', new_callable=io.StringIO) as stderr:
            self.debuglog._init_debug_log_file()
        self.assertFalse(self.debuglog._DEBUG_LOG_READY)
        self.assertIn('Cannot initialize log file', stderr.getvalue())


if __name__ == '__main__':
    unittest.main()