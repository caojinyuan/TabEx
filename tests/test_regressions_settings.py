"""TabEx 回归测试：快捷键与检查更新、书签与配置文件、颜色主题。

阅读方法：每个 test_ 开头的方法就是一个测试用例，下面的中文说明描述场景和预期。
assertEqual / assertTrue / assertFalse：检查实际结果是否等于预期、是否为真或为假。
assertRaises：检查危险或无效操作是否按预期报错；这里报错反而表示保护生效。
patch / SimpleNamespace：用可控的模拟对象代替外部服务或界面对象，不代表真实环境测试。
TemporaryDirectory：在临时目录中准备文件，退出后自动清理，不使用用户的工作文件。
setUp：每个用例执行前准备环境；setUpClass：同一组用例共用的环境只准备一次。

运行：python -m unittest discover -s tests -p "test_regressions_settings.py" -v
覆盖边界：包含真实临时文件和 Qt 窗口测试，但不覆盖真实网络盘、Everything 服务、
系统回收站、完整 Explorer 交互及长时间性能压测；截图生成不等于自动验证视觉正确性。
"""

import json
import os
from pathlib import Path
import tempfile
import time
import types
import unittest
from unittest.mock import Mock, patch
from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import QApplication, QDialog, QPushButton

from regression_support import app, patch_all


class HotkeyAndUpdateTests(unittest.TestCase):
    """自定义快捷键与检查更新（含设置窗口不显示仓库地址），共 15 个用例。网络请求全部模拟，不访问 GitHub。"""

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.module = app

    def test_optional_components_are_opt_in_from_tools_settings(self):
        with patch('tabexplorer.optional_components.component_installed', return_value=False):
            dialog = self.module.SettingsDialog({})
        self.addCleanup(dialog.deleteLater)
        from tabexplorer.i18n import tr
        self.assertEqual(
            [dialog.settings_tabs.tabText(index) for index in range(dialog.settings_tabs.count())].count(tr('工具集成')),
            1,
        )
        self.assertEqual(set(dialog.optional_component_checkboxes), {'ocr', 'documents'})
        self.assertTrue(all(not checkbox.isChecked()
                            for checkbox in dialog.optional_component_checkboxes.values()))

    def test_enabling_missing_optional_component_starts_install(self):
        with patch('tabexplorer.optional_components.component_installed', return_value=False):
            dialog = self.module.SettingsDialog({})
        self.addCleanup(dialog.deleteLater)
        with patch('tabexplorer.optional_components.component_installed', return_value=False), \
                patch.object(dialog, '_start_optional_component_install') as install:
            dialog.optional_component_checkboxes['ocr'].setChecked(True)
        install.assert_called_once_with('ocr')

    def test_source_component_can_be_uninstalled_after_confirmation(self):
        from PyQt5.QtWidgets import QMessageBox
        from tabexplorer.i18n import tr

        with patch('tabexplorer.optional_components.component_installed', return_value=True), \
                patch('sys.frozen', False, create=True):
            dialog = self.module.SettingsDialog({'optional_components': {'ocr': True}})
            self.addCleanup(dialog.deleteLater)
            self.assertTrue(dialog._component_buttons['ocr'].isEnabled())
            self.assertEqual(dialog._component_buttons['ocr'].text(), tr('卸载'))
            with patch.object(QMessageBox, 'question', return_value=QMessageBox.No), \
                    patch.object(dialog, '_start_optional_component_operation') as start:
                dialog._manage_optional_component('ocr')
                start.assert_not_called()
            with patch.object(QMessageBox, 'question', return_value=QMessageBox.Yes) as confirm, \
                    patch.object(dialog, '_start_optional_component_operation') as start:
                dialog._manage_optional_component('ocr')
                start.assert_called_once_with('ocr', uninstall=True)
                self.assertIn('Python', confirm.call_args.args[2])

    def test_source_uninstall_updates_controls_and_reports_failures(self):
        from PyQt5.QtWidgets import QMessageBox
        from tabexplorer.i18n import tr

        with patch('tabexplorer.optional_components.component_installed', return_value=True):
            dialog = self.module.SettingsDialog({'optional_components': {'ocr': True}})
        self.addCleanup(dialog.deleteLater)
        with patch('tabexplorer.optional_components.component_installed', return_value=False), \
                patch.object(QMessageBox, 'information') as notice:
            dialog._optional_component_removed('ocr', True, '')
        self.assertFalse(dialog.optional_component_checkboxes['ocr'].isChecked())
        self.assertEqual(dialog._component_buttons['ocr'].text(), tr('下载并安装'))
        notice.assert_called_once()
        with patch('tabexplorer.optional_components.component_installed', return_value=False), \
                patch.object(QMessageBox, 'warning') as warning:
            dialog._optional_component_removed('ocr', False, 'locked file')
        self.assertEqual(warning.call_args.args[2], 'locked file')

    def test_hotkey_text_parsing_accepts_qt_names(self):
        """按键文本兼容 Qt 录制结果与手写配置，统一为规范写法；不支持的写法返回 None。"""
        module = self.module
        cases = {'Ctrl+Shift+Backtab': 'Ctrl+Shift+Tab', 'alt+delete': 'Alt+Del', 'Ctrl+Return': 'Ctrl+Enter',
                 'Shift+Ctrl+t': 'Ctrl+Shift+T', 'F12': 'F12', 'Ctrl+Alt+PageDown': 'Ctrl+Alt+PgDown'}
        for text, expected in cases.items():
            self.assertEqual(module._format_hotkey(*module._parse_hotkey(text)), expected, text)
        for text in ('', 'Ctrl++', 'Meta+T', 'Ctrl+Ctrl+T', 'Ctrl+ä', 'Num+5'):
            self.assertIsNone(module._parse_hotkey(text), text)

    def test_default_bindings_are_valid(self):
        """默认快捷键全部可解析且互不冲突，与改造前的按键一致。"""
        bindings = self.module._hotkey_bindings({})
        self.assertEqual(self.module._validate_hotkey_bindings(bindings), [])
        self.assertEqual(bindings['reopen_tab'], 'Ctrl+Shift+T')
        self.assertFalse(bindings.get('quick_delete'))

    def test_force_delete_requires_explicit_confirmation(self):
        tab = Mock(spec=['_get_selected_paths', '_run_file_batch_op'])
        tab._get_selected_paths.return_value = [r'C:\work\a.txt', 'shell:::{X}', r'C:\work\dir']
        owner = types.SimpleNamespace(get_active_pane=lambda: tab, _guard_shortcuts_after_modal=Mock())
        from PyQt5.QtWidgets import QMessageBox
        with patch.object(QMessageBox, 'warning', side_effect=[QMessageBox.No, QMessageBox.Yes]) as warning:
            self.module.MainWindow.quick_delete_selected_items(owner)
            tab._run_file_batch_op.assert_not_called()
            self.module.MainWindow.quick_delete_selected_items(owner)
        self.assertEqual(warning.call_args.args[-1], QMessageBox.No)
        tab._run_file_batch_op.assert_called_once_with('force_delete', [r'C:\work\a.txt', r'C:\work\dir'])

    def test_swap_filenames_preserves_extensions_and_contents(self):
        for suffixes in (('.txt', '.txt'), ('.txt', '.jpg'), ('', '.txt')):
            with self.subTest(suffixes=suffixes), tempfile.TemporaryDirectory() as directory:
                root = Path(directory)
                first, second = root / ('first' + suffixes[0]), root / ('second' + suffixes[1])
                first.write_text('first content', encoding='utf-8')
                second.write_text('second content', encoding='utf-8')
                self.module._swap_filenames([str(first), str(second)])
                self.assertEqual((root / ('second' + suffixes[0])).read_text(encoding='utf-8'), 'first content')
                self.assertEqual((root / ('first' + suffixes[1])).read_text(encoding='utf-8'), 'second content')
                self.assertEqual(len(list(root.iterdir())), 2)

    def test_swap_filenames_rejects_conflict_and_invalid_selection(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            first, second, conflict = root / 'first.txt', root / 'second.jpg', root / 'second.txt'
            for path in (first, second, conflict):
                path.write_text(path.name, encoding='utf-8')
            for paths in ([str(first)], [str(first), str(root)], [str(first), str(first)]):
                with self.subTest(paths=paths), self.assertRaises(ValueError):
                    self.module._plan_swap_filenames(paths)
            with self.assertRaises(FileExistsError):
                self.module._swap_filenames([str(first), str(second)])
            self.assertEqual(conflict.read_text(encoding='utf-8'), 'second.txt')
            self.assertEqual(first.read_text(encoding='utf-8'), 'first.txt')
            self.assertEqual(second.read_text(encoding='utf-8'), 'second.jpg')

    def test_swap_filenames_rolls_back_after_final_move_fails(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            first, second = root / 'first.txt', root / 'second.txt'
            first.write_text('first', encoding='utf-8')
            second.write_text('second', encoding='utf-8')
            rename = os.rename
            calls = []

            def failing_rename(source, target):
                calls.append((source, target))
                if len(calls) == 3:
                    raise PermissionError('locked')
                return rename(source, target)

            with patch('tabexplorer.fileops.os.rename', side_effect=failing_rename):
                with self.assertRaises(PermissionError):
                    self.module._swap_filenames([str(first), str(second)])
            self.assertEqual(first.read_text(encoding='utf-8'), 'first')
            self.assertEqual(second.read_text(encoding='utf-8'), 'second')
            self.assertEqual(len(list(root.iterdir())), 2)

    def test_swap_filenames_reports_failed_rollback_location(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            first, second = root / 'first.txt', root / 'second.txt'
            first.write_text('first', encoding='utf-8')
            second.write_text('second', encoding='utf-8')
            rename = os.rename
            calls = []

            def failing_rename(source, target):
                calls.append((source, target))
                if len(calls) >= 3:
                    raise PermissionError('locked')
                return rename(source, target)

            with patch('tabexplorer.fileops.os.rename', side_effect=failing_rename):
                with self.assertRaises(OSError) as caught:
                    self.module._swap_filenames([str(first), str(second)])
            self.assertIn('.tabex-swap-', str(caught.exception))
            self.assertIn('locked', str(caught.exception))
            self.assertEqual(sorted(path.read_text(encoding='utf-8') for path in root.iterdir()), ['first', 'second'])

    def test_swap_shortcut_requires_confirmation(self):
        from PyQt5.QtWidgets import QMessageBox
        with tempfile.TemporaryDirectory() as directory:
            first, second = Path(directory) / 'first.txt', Path(directory) / 'second.txt'
            first.write_text('first', encoding='utf-8')
            second.write_text('second', encoding='utf-8')
            owner = Mock()
            owner.config = {}
            owner.get_active_pane.return_value._is_cleaning_up = False
            owner.get_active_pane.return_value._get_selected_paths.return_value = [str(first), str(second)]
            owner.get_active_pane.return_value.request_selected_paths.side_effect = (
                lambda success, error: success([str(first), str(second)]))
            owner.swap_selected_filenames.side_effect = lambda: self.module.MainWindow.swap_selected_filenames(owner)
            with patch.object(QMessageBox, 'question', return_value=QMessageBox.No) as question, \
                    patch_all('show_toast'):
                self.assertTrue(self.module.MainWindow._run_shortcut(owner, 0x41, False, False, True))
                self.assertIn(str(first), question.call_args.args[2])
            self.assertEqual(first.read_text(encoding='utf-8'), 'first')
            self.assertEqual(second.read_text(encoding='utf-8'), 'second')
            owner._guard_shortcuts_after_modal.assert_called_once_with()
            with patch.object(QMessageBox, 'question', return_value=QMessageBox.Yes), patch_all('show_toast'):
                self.assertTrue(self.module.MainWindow._run_shortcut(owner, 0x41, False, False, True))
            self.assertEqual(first.read_text(encoding='utf-8'), 'second')
            self.assertEqual(second.read_text(encoding='utf-8'), 'first')

    def test_validation_reports_unsafe_and_duplicate_bindings(self):
        """缺少修饰键、占用 Explorer 文件快捷键、与 Ctrl+数字冲突或重复分配时报错。"""
        validate = self.module._validate_hotkey_bindings
        bindings = self.module._hotkey_bindings({})
        cases = (('search', 'T'), ('search', 'Ctrl+C'), ('search', 'Ctrl+3'), ('search', 'Ctrl+W'), ('search', 'Ctrl+ä'))
        for command, text in cases:
            with self.subTest(text=text):
                self.assertEqual(len(validate(dict(bindings, **{command: text}))), 1)
        self.assertEqual(validate(dict(bindings, search='Ctrl+3'), number_switch_enabled=False), [])
        self.assertEqual(validate(dict(bindings, search='', close_tab='')), [])

    def test_remapped_hotkey_dispatches_new_combination_only(self):
        """改键后新组合触发原命令，旧组合失效；清空按键即停用。"""
        host = Mock()
        host.config = {'hotkeys': {}, 'hotkey_bindings': {'search': 'Ctrl+E', 'refresh': ''}}
        run = self.module.MainWindow._run_shortcut
        self.assertTrue(run(host, 0x45, True, False, False))
        self.assertFalse(run(host, 0x46, True, False, False))
        self.assertFalse(run(host, 0x74, False, False, False))
        host.show_search_dialog.assert_called_once_with()
        host.refresh_current_tab.assert_not_called()

    def test_shell_key_filter_follows_bindings(self):
        """交给 TabEx 的组合随绑定变化；关闭 Ctrl+数字后数字键交还 Explorer。"""
        combos = self.module._hotkey_reserved_combos(
            {'hotkey_bindings': {'search': 'Ctrl+E'}, 'hotkeys': {'switch_tab_number': False}})
        self.assertIn((True, False, 0x45), combos)
        self.assertNotIn((True, False, 0x46), combos)
        self.assertNotIn((True, False, 0x31), combos)
        self.assertIn((False, False, 0x74), combos)

    def test_shortcut_footer_scrolls_with_list(self):
        from PyQt5.QtWidgets import QApplication, QLabel, QPushButton, QScrollArea
        dialog = self.module.SettingsDialog({})
        self.addCleanup(dialog.deleteLater)
        dialog.settings_tabs.setCurrentWidget(dialog._hotkey_group.parentWidget())
        dialog.show()
        QApplication.processEvents()
        scroll = dialog._hotkey_group.findChild(QScrollArea)
        switch = dialog.hotkey_switch_tab_number
        tip = next(label for label in dialog._hotkey_group.findChildren(QLabel) if label.wordWrap())
        reset = next(button for button in dialog._hotkey_group.findChildren(QPushButton)
                     if button.text() == self.module.tr('恢复默认按键'))
        footer = (switch, tip, reset)
        for widget in footer:
            self.assertTrue(scroll.widget().isAncestorOf(widget))
            self.assertTrue(widget.visibleRegion().isEmpty())
        def top(widget):
            return widget.mapTo(scroll.widget(), widget.rect().topLeft()).y()
        self.assertLess(max(map(top, dialog.hotkey_edits.values())), top(switch))
        self.assertLess(top(switch), top(tip))
        self.assertLess(top(tip), top(reset))
        scroll.verticalScrollBar().setValue(scroll.verticalScrollBar().maximum())
        QApplication.processEvents()
        for widget in footer:
            self.assertFalse(widget.visibleRegion().isEmpty())

    def test_settings_dialog_blocks_conflicts_and_restores_defaults(self):
        """设置窗口录入重复按键时拒绝保存，恢复默认后可保存；不写入实际配置。"""
        from PyQt5.QtGui import QKeySequence
        from PyQt5.QtWidgets import QCheckBox
        dialog = self.module.SettingsDialog({'hotkey_bindings': {'go_back': 'Alt+B'}})
        self.addCleanup(dialog.deleteLater)
        self.assertEqual(dialog.hotkey_edits['go_back'].keySequence().toString(QKeySequence.PortableText), 'Alt+B')
        forward_switch = next(box for box in dialog.findChildren(QCheckBox) if box.text() == self.module.tr('前进'))
        dialog.hotkey_navigate.setChecked(False)
        self.assertFalse(forward_switch.isChecked())
        dialog.hotkey_edits['search'].setKeySequence(QKeySequence('Ctrl+W'))
        bindings, errors = dialog._collect_hotkey_bindings()
        self.assertEqual(bindings['search'], 'Ctrl+W')
        self.assertEqual(len(errors), 1)
        with patch('PyQt5.QtWidgets.QMessageBox.warning') as warning:
            dialog.accept()
        warning.assert_called_once()
        self.assertNotEqual(dialog.result(), QDialog.Accepted)
        dialog._reset_hotkey_bindings()
        bindings, errors = dialog._collect_hotkey_bindings()
        self.assertEqual(errors, [])
        self.assertEqual(bindings, self.module._hotkey_bindings({}))

    def test_multi_row_setting_defaults_off_and_survives_reload(self):
        from PyQt5.QtWidgets import QWidget
        from tabexplorer.persistence import ConfigStore
        with tempfile.TemporaryDirectory() as directory:
            store = ConfigStore(os.path.join(directory, 'config.json'))
            config = store.load()
            self.assertFalse(config['multi_row_tabs'])
            parent = QWidget()
            parent.config = config
            parent.save_config = lambda: store.save(parent.config)
            parent.apply_tortoisegit_buttons_config = Mock()
            parent.setup_shortcuts = Mock()
            self.addCleanup(parent.deleteLater)
            dialog = self.module.SettingsDialog(config, parent)
            self.addCleanup(dialog.deleteLater)
            self.assertFalse(dialog.multi_row_tabs_cb.isChecked())
            dialog.multi_row_tabs_cb.setChecked(True)
            dialog.auto_startup_cb.setChecked(False)
            with patch.object(dialog, '_is_auto_startup_enabled', return_value=False):
                dialog.accept()
            self.assertEqual(dialog.result(), QDialog.Accepted)
            restored = self.module.SettingsDialog(store.load())
            self.addCleanup(restored.deleteLater)
            self.assertTrue(restored.multi_row_tabs_cb.isChecked())

    def test_screenshot_hotkey_row_is_editable_and_has_its_own_switch(self):
        """屏幕截图的按键框和启用开关都可操作（不是灰色禁用），并能改键、关闭。"""
        from PyQt5.QtGui import QKeySequence
        dialog = self.module.SettingsDialog({})
        self.addCleanup(dialog.deleteLater)
        self.assertTrue(dialog.hotkey_edits['screenshot'].isEnabled())
        self.assertTrue(dialog.hotkey_screenshot.isEnabled())
        self.assertTrue(dialog.hotkey_screenshot.isChecked())
        dialog.hotkey_edits['screenshot'].setKeySequence(QKeySequence('Ctrl+Shift+X'))
        dialog.hotkey_screenshot.setChecked(False)
        bindings, errors = dialog._collect_hotkey_bindings()
        self.assertEqual((bindings['screenshot'], errors), ('Ctrl+Shift+X', []))
        self.assertFalse(dialog.hotkey_screenshot.isChecked())

    def test_screenshot_hotkey_conflict_warns_once_and_survives_window_deletion(self):
        """全局热键注册失败时延迟提示一次；窗口在提示前被销毁也不会抛异常（PyQt 回调异常会使进程崩溃）。"""
        from PyQt5.QtTest import QTest
        from PyQt5.QtWidgets import QWidget

        def make_owner():
            owner = QWidget()
            owner.config = {}
            owner.screenshot = Mock(apply_hotkey=Mock(return_value=False))
            owner._warn_screenshot_hotkey_unavailable = types.MethodType(
                self.module.MainWindow._warn_screenshot_hotkey_unavailable, owner)
            return owner

        survivor, doomed = make_owner(), make_owner()
        with patch_all('show_toast') as show_toast:
            self.module.MainWindow._apply_screenshot_hotkey(survivor)
            self.module.MainWindow._apply_screenshot_hotkey(doomed)
            doomed.deleteLater()
            QTest.qWait(1700)
        self.assertEqual(show_toast.call_count, 1)
        self.assertIs(show_toast.call_args[0][0], survivor)

    def fake_urlopen(self, release, head):
        import io
        import json
        def opener(request, timeout=None):
            url = request.full_url
            if url == self.module.UPDATE_RELEASE_API:
                return io.BytesIO(json.dumps(release).encode('utf-8'))
            self.assertEqual(url, self.module.UPDATE_SOURCE_URL.format(tag=release['tag_name']))
            return io.BytesIO(head.encode('utf-8'))
        return opener

    def test_release_version_read_from_tagged_source(self):
        """发布标签与软件版本号不同，版本号从该标签源码开头读取；仓库外链接被替换。"""
        release = {'tag_name': 'v1.14.0', 'html_url': 'https://example.com/evil'}
        head = '# header\nAPP_VERSION = "3.80"\n'
        with patch('urllib.request.urlopen', side_effect=self.fake_urlopen(release, head)):
            result = self.module._fetch_latest_release()
        self.assertEqual(result, {'tag': 'v1.14.0', 'version': '3.80', 'url': self.module.UPDATE_RELEASES_PAGE})
        with patch('urllib.request.urlopen', side_effect=self.fake_urlopen(dict(release, tag_name='../x'), head)):
            with self.assertRaises(ValueError):
                self.module._fetch_latest_release()
        self.assertGreater(self.module._version_tuple('3.100'), self.module._version_tuple('v3.99'))
        self.assertGreater(self.module._version_tuple('4.01'), self.module._version_tuple('3.100'))
        self.assertGreater(self.module._version_tuple('4.02'), self.module._version_tuple('4.01'))

    def test_update_errors_are_readable(self):
        """GitHub 限流和超时转换为可读提示。"""
        import socket
        import urllib.error
        limited = urllib.error.HTTPError(self.module.UPDATE_RELEASE_API, 403, 'rate limited', {}, None)
        self.assertIn('频繁', self.module._update_error_text(limited))
        self.assertIn('超时', self.module._update_error_text(socket.timeout()))

    def update_host(self):
        host = types.SimpleNamespace(config={}, save_config=Mock(), _update_worker=object())
        return host

    def test_update_notice_once_per_version_for_auto_check(self):
        """自动检查发现新版本只提醒一次；手动检查总是提示结果。"""
        finished = self.module.MainWindow._on_update_check_finished
        host = self.update_host()
        newer = {'tag': 'v9', 'version': '99.0', 'url': self.module.UPDATE_RELEASES_PAGE}
        with patch_all('show_toast') as toast, patch_all('show_update_dialog') as dialog:
            finished(host, dict(newer, manual=False))
            finished(host, dict(newer, manual=False))
            self.assertEqual(toast.call_count, 1)
            self.assertEqual(toast.call_args.kwargs['action_text'], '查看更新')
            dialog.assert_not_called()
            finished(host, dict(newer, manual=True))
            self.assertEqual(toast.call_count, 1)
            dialog.assert_called_once()
            finished(host, {'tag': 'v1', 'version': '1.0', 'url': '', 'manual': True})
            self.assertIn('最新版本', toast.call_args.args[2])
        self.assertIsNone(host._update_worker)
        self.assertGreater(host.config['last_update_check'], 0)
        self.assertEqual(host.config['update_notified_version'], '99.0')

    def test_update_dialog_stays_on_top_of_modal_settings(self):
        """从设置窗口（模态）检查更新时，更新窗口要在最上层可操作；没有模态窗口时保持非模态。"""
        from PyQt5.QtCore import Qt
        from PyQt5.QtWidgets import QApplication, QDialog, QWidget
        from tabexplorer.updates import show_update_dialog
        owner = QWidget()
        self.addCleanup(owner.deleteLater)
        result = {'version': '99.0', 'url': '', 'manifest': None}

        plain = show_update_dialog(owner, result)
        self.assertEqual(plain.windowModality(), Qt.NonModal)
        plain.close()

        settings = QDialog(owner)
        self.addCleanup(settings.deleteLater)
        settings.setWindowModality(Qt.ApplicationModal)
        settings.show()
        QApplication.processEvents()
        self.assertIs(QApplication.activeModalWidget(), settings)
        dialog = show_update_dialog(owner, result)
        QApplication.processEvents()
        try:
            self.assertEqual(dialog.windowModality(), Qt.ApplicationModal)
            self.assertIs(QApplication.activeModalWidget(), dialog)
        finally:
            dialog.close()
            settings.close()

    def test_update_errors_silent_for_auto_check(self):
        """自动检查失败不打扰用户且不记录检查时间；手动检查失败给出警告。"""
        finished = self.module.MainWindow._on_update_check_finished
        host = self.update_host()
        with patch_all('show_toast') as toast:
            finished(host, {'error': 'offline', 'manual': False})
            toast.assert_not_called()
            finished(host, {'error': 'offline', 'manual': True})
            self.assertEqual(toast.call_args.kwargs['level'], 'warning')
        self.assertNotIn('last_update_check', host.config)

    def test_auto_update_check_is_opt_in(self):
        """自动检查默认关闭，v3.76 遗留的旧开关不生效；开启后距上次检查满一天才再次查询。"""
        check = self.module.MainWindow._maybe_auto_check_updates
        host = types.SimpleNamespace(config={'auto_check_updates': True}, check_for_updates=Mock())
        check(host)
        host.config = {'auto_update_check': True, 'last_update_check': time.time()}
        check(host)
        host.check_for_updates.assert_not_called()
        host.config['last_update_check'] = 0
        check(host)
        host.check_for_updates.assert_called_once_with(manual=False)

    def test_config_load_drops_legacy_default_on_key(self):
        """读取 v3.76 写入的配置时丢弃旧的默认开启值，自动检查保持关闭。只读写临时目录。"""
        import json
        with tempfile.TemporaryDirectory() as directory:
            Path(directory, 'config.json').write_text(json.dumps(
                {'auto_check_updates': True, 'language': self.module._app_language}), encoding='utf-8')
            with patch_all('get_app_data_path',
                              side_effect=lambda *parts: os.path.join(directory, *parts)):
                config = self.module.MainWindow.load_config(types.SimpleNamespace())
        self.assertNotIn('auto_check_updates', config)
        self.assertIs(config['auto_update_check'], False)

    def test_settings_update_link_hides_repository_address(self):
        """设置窗口显示当前版本与发布页链接，窗口内任何文字和提示都不出现仓库地址或作者账号。

        场景：中英文界面各打开一次设置窗口，把富文本转成实际显示的文字后检查。
        """
        from PyQt5.QtGui import QTextDocument
        from PyQt5.QtWidgets import QAbstractButton, QGroupBox, QLabel, QWidget
        page = self.module.UPDATE_RELEASES_PAGE
        account = page.split('/')[3]
        self.addCleanup(self.module._set_app_language, self.module._app_language)

        def shown(text):
            document = QTextDocument()
            document.setHtml(text)
            return document.toPlainText()

        for language, link_text in (
                ('zh', f'检查更新: 当前版本：v{self.module.APP_VERSION} 打开发布页'),
                ('en', f'Check for Updates: Current version: v{self.module.APP_VERSION} Open Releases')):
            with self.subTest(language=language):
                self.module._set_app_language(language)
                dialog = self.module.SettingsDialog({})
                self.addCleanup(dialog.deleteLater)
                links = [label for label in dialog.findChildren(QLabel) if f'href="{page}"' in label.text()]
                self.assertEqual([shown(label.text()) for label in links], [link_text])
                self.assertTrue(links[0].openExternalLinks())
                self.assertFalse(links[0].wordWrap())
                self.assertEqual(links[0].alignment() & Qt.AlignHorizontal_Mask, Qt.AlignLeft)
                for widget in dialog.findChildren(QWidget):
                    texts = [widget.toolTip()]
                    if isinstance(widget, (QLabel, QAbstractButton)):
                        texts.append(shown(widget.text()) if isinstance(widget, QLabel) else widget.text())
                    elif isinstance(widget, QGroupBox):
                        texts.append(widget.title())
                    for text in texts:
                        self.assertNotIn('github.com', text)
                        self.assertNotIn(account, text)

    def test_general_page_contains_language_theme_and_update_controls(self):
        from PyQt5.QtWidgets import QDialogButtonBox, QLabel, QScrollArea, QWidget

        self.addCleanup(self.module._set_app_language, self.module._app_language)
        for language in ('zh', 'en'):
            with self.subTest(language=language):
                self.module._set_app_language(language)
                owner = QWidget()
                owner.check_for_updates = Mock()
                dialog = self.module.SettingsDialog(
                    {'language': language, 'theme': 'light', 'auto_update_check': True}, owner)
                self.addCleanup(owner.deleteLater)
                dialog._auto_height_timer.stop()
                dialog.setFixedHeight(450)
                dialog.show()
                self.app.processEvents()
                page = dialog.settings_tabs.widget(0)
                self.assertIsInstance(page, QScrollArea)
                controls = (dialog.lang_combo, dialog.theme_combo, dialog.check_update_button, dialog.auto_update_cb)
                for control in controls:
                    self.assertTrue(page.isAncestorOf(control))
                link = next(label for label in page.findChildren(QLabel)
                            if f'href="{self.module.UPDATE_RELEASES_PAGE}"' in label.text())
                self.assertEqual(link.mapTo(page.widget(), link.rect().topLeft()).x(),
                                 dialog.auto_update_cb.mapTo(page.widget(), dialog.auto_update_cb.rect().topLeft()).x())
                self.assertLess(dialog.check_update_button.x(),
                                page.widget().width() - dialog.check_update_button.width() - 10)
                self.assertEqual(dialog.lang_combo.currentData(), language)
                self.assertEqual(dialog.theme_combo.currentData(), 'light')
                self.assertTrue(dialog.auto_update_cb.isChecked())
                self.assertGreater(page.verticalScrollBar().maximum(), 0)
                for control in (*controls, link):
                    page.ensureWidgetVisible(control)
                    self.app.processEvents()
                    center = control.mapTo(page.viewport(), control.rect().center())
                    self.assertTrue(page.viewport().rect().contains(center))
                dialog.check_update_button.click()
                owner.check_for_updates.assert_called_once_with(manual=True)
                dialog.settings_tabs.setCurrentIndex(1)
                self.app.processEvents()
                for control in (*controls, link):
                    self.assertFalse(control.isVisible())
                self.assertTrue(dialog.findChild(QDialogButtonBox).isVisible())
                dialog.close()

    def test_general_page_values_are_saved(self):
        from PyQt5.QtWidgets import QWidget
        from tabexplorer.persistence import ConfigStore

        self.addCleanup(self.module._set_app_language, self.module._app_language)
        with tempfile.TemporaryDirectory() as directory:
            store = ConfigStore(os.path.join(directory, 'config.json'))
            config = store.load()
            config['language'] = 'zh'
            parent = QWidget()
            self.addCleanup(parent.deleteLater)
            parent.config = config
            parent.save_config = lambda: store.save(parent.config)
            parent.apply_tortoisegit_buttons_config = Mock()
            parent.setup_shortcuts = Mock()
            dialog = self.module.SettingsDialog(config, parent)
            self.addCleanup(dialog.deleteLater)
            dialog.lang_combo.setCurrentIndex(dialog.lang_combo.findData('en'))
            dialog.theme_combo.setCurrentIndex(dialog.theme_combo.findData('light'))
            dialog.auto_update_cb.setChecked(True)
            dialog.auto_startup_cb.setChecked(False)
            with patch.object(dialog, '_is_auto_startup_enabled', return_value=False), \
                    patch('PyQt5.QtWidgets.QMessageBox.information'):
                dialog.accept()
            self.assertEqual(dialog.result(), QDialog.Accepted)
            restored = store.load()
            self.assertEqual((restored['language'], restored['theme'], restored['auto_update_check']),
                             ('en', 'light', True))

    def test_feature_switch_hides_pages_and_preserves_existing_configuration(self):
        from copy import deepcopy
        from PyQt5.QtWidgets import QWidget
        from tabexplorer.i18n import tr

        config = {
            'ai_chat': {'enabled': True, 'panel_visible': True, 'vio_agent_mode': True,
                        'model': 'VIO:obsolete', 'api_key_protected': 'old-key'},
            'mcp': {'enabled': True, 'host': 'invalid', 'token_protected': 'old-token'},
        }
        original = deepcopy(config)
        parent = QWidget()
        self.addCleanup(parent.deleteLater)
        parent.config = config
        parent.save_config = Mock()
        parent.apply_tortoisegit_buttons_config = Mock()
        parent.setup_shortcuts = Mock()
        with patch('tabexplorer.settings.ENABLE_AI_MCP', False):
            dialog = self.module.SettingsDialog(config, parent)
            self.addCleanup(dialog.deleteLater)
            tabs = [dialog.settings_tabs.tabText(i) for i in range(dialog.settings_tabs.count())]
            self.assertNotIn(tr('AI 助手'), tabs)
            self.assertNotIn(tr('MCP'), tabs)
            dialog.auto_startup_cb.setChecked(False)
            with patch.object(dialog, '_is_auto_startup_enabled', return_value=False), \
                    patch('PyQt5.QtWidgets.QMessageBox.warning') as warning:
                dialog.accept()
            self.assertEqual(dialog.result(), QDialog.Accepted)
            warning.assert_not_called()
            self.assertEqual(config['ai_chat'], original['ai_chat'])
            self.assertEqual(config['mcp'], original['mcp'])
        with patch('tabexplorer.settings.ENABLE_AI_MCP', True):
            enabled = self.module.SettingsDialog(config)
            self.addCleanup(enabled.deleteLater)
            tabs = [enabled.settings_tabs.tabText(i) for i in range(enabled.settings_tabs.count())]
            self.assertIn(tr('AI 助手'), tabs)
            self.assertIn(tr('MCP'), tabs)

    def test_other_tab_groups_file_operations_screenshot_and_worktime_switch(self):
        from PyQt5.QtWidgets import QDialog, QWidget
        from tabexplorer.i18n import tr
        config = {'enable_worktime': True}
        parent = QWidget()
        self.addCleanup(parent.deleteLater)
        parent.config = config
        parent.save_config = Mock()
        parent.apply_tortoisegit_buttons_config = Mock()
        parent.setup_shortcuts = Mock()
        parent.apply_worktime_config = Mock()
        with patch('tabexplorer.settings.ENABLE_AI_MCP', False):
            dialog = self.module.SettingsDialog(config, parent)
            self.addCleanup(dialog.deleteLater)
            tabs = [dialog.settings_tabs.tabText(i) for i in range(dialog.settings_tabs.count())]
            self.assertIn(tr('其它'), tabs)
            self.assertNotIn(tr('截图'), tabs)
            self.assertNotIn(tr('文件操作'), tabs)
            other = dialog.settings_tabs.widget(tabs.index(tr('其它')))
            self.assertTrue(other.isAncestorOf(dialog.worktime_cb))
            self.assertTrue(other.isAncestorOf(dialog.speed_limit_combo))
            self.assertTrue(other.isAncestorOf(dialog.screenshot_retention_spin))
            self.assertTrue(dialog.worktime_cb.isChecked())
            dialog.worktime_cb.setChecked(False)
            with patch.object(dialog, '_is_auto_startup_enabled', return_value=dialog.auto_startup_cb.isChecked()):
                dialog.accept()
        self.assertEqual(dialog.result(), QDialog.Accepted)
        self.assertFalse(config['enable_worktime'])
        parent.apply_worktime_config.assert_called_once_with()

    def test_feature_switch_blocks_mcp_and_chat_when_configured_enabled(self):
        from tabexplorer.mainwindow import MainWindow

        host = types.SimpleNamespace(
            config={'mcp': {'enabled': True, 'token': 'x' * 32}, 'ai_chat': {'enabled': True}},
            _mcp_http_service=None, _mcp_server_signature=None, _stop_mcp_server=Mock(),
            _ensure_chat_panel_created=Mock(),
        )
        with patch('tabexplorer.ai_mixin.ENABLE_AI_MCP', False), \
                patch('tabexplorer.mcp_server.McpHttpService') as service, \
                patch('tabexplorer.ai_mixin.show_toast') as toast:
            MainWindow.apply_mcp_server_config(host)
            MainWindow.toggle_chat_panel(host)
            self.assertFalse(MainWindow.send_prompt_to_ai(host, 'test'))
        host._stop_mcp_server.assert_called_once()
        service.assert_not_called()
        host._ensure_chat_panel_created.assert_not_called()
        toast.assert_called_once()
        host._mcp_ui_bridge = types.SimpleNamespace(get_context=Mock())
        with patch('tabexplorer.ai_mixin.ENABLE_AI_MCP', True), \
                patch('tabexplorer.mcp_server.McpHttpService') as service:
            service.return_value.address = ('127.0.0.1', 8765)
            MainWindow.apply_mcp_server_config(host)
        service.return_value.start.assert_called_once()
        self.assertIs(host._mcp_http_service, service.return_value)

    def test_feature_switch_controls_restoring_visible_chat(self):
        from contextlib import nullcontext
        from tabexplorer.mainwindow import MainWindow

        for enabled in (False, True):
            with self.subTest(enabled=enabled):
                host = types.SimpleNamespace(
                    config={'enable_explorer_monitor': False,
                            'ai_chat': {'enabled': True, 'panel_visible': True}},
                    _update_window_title=Mock(), _batch_tab_restore=nullcontext,
                    _restore_startup_tabs=Mock(), start_instance_server=Mock(),
                    save_session_snapshot=Mock(), _ensure_chat_panel_created=Mock(),
                    chat_panel=Mock(), ai_chat_btn=Mock(), dpi_scale=1,
                    splitter=Mock(), get_current_tab_widget=Mock(return_value=None),
                    _warn_recovered_data_files=Mock(), _repair_startup_shortcut=Mock(),
                )
                host.splitter.sizes.return_value = [700, 0]
                with patch('tabexplorer.mainwindow.ENABLE_AI_MCP', enabled), \
                        patch('PyQt5.QtCore.QTimer.singleShot'):
                    MainWindow._delayed_initialization(host)
                self.assertEqual(host._ensure_chat_panel_created.called, enabled)
                self.assertEqual(host.chat_panel.setVisible.called, enabled)

    def test_resource_setting_preserves_legacy_value_without_bottom_statusbar_option(self):
        import json
        from PyQt5.QtWidgets import QCheckBox
        from tabexplorer.persistence import ConfigStore

        with tempfile.TemporaryDirectory() as directory:
            path = os.path.join(directory, 'config.json')
            Path(path).write_text(json.dumps({'show_bottom_statusbar': False,
                                               'show_resource_usage_in_statusbar': True}), encoding='utf-8')
            config = ConfigStore(path).load()
            self.assertNotIn('show_bottom_statusbar', config)
            self.assertTrue(config['show_resource_usage_in_statusbar'])
            dialog = self.module.SettingsDialog(config)
            self.addCleanup(dialog.deleteLater)
            self.assertTrue(dialog.resource_usage_cb.isChecked())
            self.assertEqual(dialog.resource_usage_cb.text(), self.module.tr('顶部显示 CPU/内存占用'))
            self.assertFalse(hasattr(dialog, 'bottom_statusbar_cb'))
            self.assertNotIn(self.module.tr('显示底部状态栏（状态/CPU信息）'),
                             [box.text() for box in dialog.findChildren(QCheckBox)])


class BookmarkDataTests(unittest.TestCase):
    """书签与配置文件的读取、保存、导入导出和损坏保护，共 5 个用例。只读写临时目录。"""

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.module = app

    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.path = self.root / 'bookmarks.json'

    @staticmethod
    def tree():
        return {'bookmark_bar': {'id': '1', 'name': 'bar', 'type': 'folder', 'children': [
            {'id': '2', 'name': 'Docs', 'type': 'url', 'url': 'C:\\Docs'},
            {'id': '3', 'name': 'Group', 'type': 'folder', 'children': [
                {'id': '4', 'name': 'Inner', 'type': 'url', 'url': 'C:\\Inner'}]}]}}

    def manager(self):
        return self.module.BookmarkManager(str(self.path))

    def saved(self):
        return json.loads(self.path.read_text(encoding='utf-8'))

    def dialog_host(self, manager):
        return types.SimpleNamespace(bookmark_manager=manager, populate_tree=Mock(), parent=lambda: None)

    def test_debounced_and_immediate_saves_round_trip(self):
        """连续修改合并为一次延迟写入；写入带 roots 包装且不残留临时文件；有无 roots 包装都能读取。"""
        manager = self.manager()
        self.assertEqual((manager.get_tree(), manager.recovered_backup), ({}, ''))
        manager.bookmark_tree = self.tree()
        for _ in range(3):
            manager.save_bookmarks()
        self.assertFalse(self.path.exists())
        deadline = time.monotonic() + 5
        while not self.path.exists() and time.monotonic() < deadline:
            self.app.processEvents()
            time.sleep(0.01)
        self.assertEqual(self.saved(), {'roots': self.tree()})
        self.assertFalse(manager._pending_save)
        self.assertEqual(list(self.root.glob('*.tmp')), [])
        self.assertEqual(self.manager().get_tree(), self.tree())
        self.path.write_text(json.dumps(self.tree()), encoding='utf-8')
        self.assertEqual(self.manager().get_tree(), self.tree())

    def test_failed_save_keeps_previous_file(self):
        """替换文件失败时保留上一次成功保存的内容并清理临时文件。"""
        manager = self.manager()
        manager.bookmark_tree = self.tree()
        manager.save_bookmarks(immediate=True)
        manager.bookmark_tree = {}
        with patch.object(self.module.os, 'replace', side_effect=PermissionError('locked')):
            manager.save_bookmarks(immediate=True)
        self.assertEqual(self.saved(), {'roots': self.tree()})
        self.assertEqual(list(self.root.glob('*.tmp')), [])

    def test_unreadable_files_are_kept_instead_of_overwritten(self):
        """书签或配置文件损坏、顶层不是对象时改名保留；随后保存新内容不会覆盖原数据，启动后提示用户。"""
        for content in ('{"roots": {', '[1, 2]'):
            with self.subTest(content=content):
                self.path.write_text(content, encoding='utf-8')
                manager = self.manager()
                self.assertEqual(manager.get_tree(), {})
                backup = Path(manager.recovered_backup)
                self.assertTrue(backup.name.startswith('bookmarks.json.broken-'))
                manager.bookmark_tree = self.tree()
                manager.save_bookmarks(immediate=True)
                self.assertEqual(backup.read_text(encoding='utf-8'), content)
                backup.unlink()
        config_path = self.root / 'config.json'
        config_path.write_text('{"pinned_tabs": [', encoding='utf-8')
        host = types.SimpleNamespace()
        with patch_all('get_app_data_path',
                          side_effect=lambda *parts: os.path.join(str(self.root), *parts)):
            config = self.module.MainWindow.load_config(host)
        self.assertIn('hotkeys', config)
        self.assertFalse(config_path.exists())
        self.assertEqual(Path(host._config_recovered_backup).read_text(encoding='utf-8'), '{"pinned_tabs": [')
        host.bookmark_manager = types.SimpleNamespace(recovered_backup='')
        with patch_all('show_toast') as toast:
            self.module.MainWindow._warn_recovered_data_files(host)
        toast.assert_called_once()
        self.assertIn(Path(host._config_recovered_backup).name, toast.call_args.args[2])
        self.assertEqual(toast.call_args.kwargs['level'], 'warning')

    def test_export_uses_memory_and_reimport_gets_fresh_ids(self):
        """导出使用内存中尚未落盘的书签；重复导入自己的导出文件时追加内容并重新编号，不产生重复 ID。"""
        from PyQt5.QtWidgets import QFileDialog
        manager = self.manager()
        manager.bookmark_tree = self.tree()
        exported = self.root / 'export.json'
        host = self.dialog_host(manager)
        dialog = self.module.BookmarkManagerDialog
        with patch_all('show_toast'), \
                patch.object(QFileDialog, 'getSaveFileName', return_value=(str(exported), '')), \
                patch.object(QFileDialog, 'getOpenFileName', return_value=(str(exported), '')):
            dialog.export_bookmarks(host)
            self.assertEqual(json.loads(exported.read_text(encoding='utf-8')), {'roots': self.tree()})
            dialog.import_bookmarks(host)
        bar = manager.get_tree()['bookmark_bar']
        self.assertEqual([child['name'] for child in bar['children']], ['Docs', 'Group', 'Docs', 'Group'])
        self.assertEqual(bar['children'][:2], self.tree()['bookmark_bar']['children'])

        def ids(node):
            yield node['id']
            for child in node.get('children', []):
                yield from ids(child)

        all_ids = list(ids(bar))
        self.assertEqual(len(all_ids), 7)
        self.assertEqual(len(set(all_ids)), 7)
        self.assertEqual(self.saved(), {'roots': manager.get_tree()})
        host.populate_tree.assert_called_once()

    def test_import_rejects_invalid_file_and_creates_missing_bar(self):
        """缺少书签栏的文件被拒绝且不改动现有书签；当前没有书签栏时导入会自动创建，导入内容不会丢失。"""
        from PyQt5.QtWidgets import QFileDialog
        manager = self.manager()
        host = self.dialog_host(manager)
        source = self.root / 'import.json'
        with patch.object(QFileDialog, 'getOpenFileName', return_value=(str(source), '')), \
                patch_all('show_toast') as toast:
            source.write_text(json.dumps({'other': {}}), encoding='utf-8')
            self.module.BookmarkManagerDialog.import_bookmarks(host)
            self.assertEqual(toast.call_args.kwargs['level'], 'warning')
            self.assertEqual(manager.get_tree(), {})
            host.populate_tree.assert_not_called()
            source.write_text(json.dumps({'roots': self.tree()}), encoding='utf-8')
            self.module.BookmarkManagerDialog.import_bookmarks(host)
        bar = manager.get_tree()['bookmark_bar']
        self.assertEqual([child['name'] for child in bar['children']], ['Docs', 'Group'])
        self.assertEqual(self.saved(), {'roots': manager.get_tree()})


class ThemeTests(unittest.TestCase):
    """颜色主题：样式换色、图标重新着色、标题栏、跟随系统切换、Shell 视图重建、全部主题的对比度与原生视图叠色、
    强调色板换算、面包屑分隔符颜色、Windows 11 窗口边框色、输入控件外框色与深色底上的标签分组色，共 16 个用例。

    不调用未公开的 Win32 深色接口（已替换），每个用例结束恢复浅色。"""

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.module = app

    def setUp(self):
        native = patch_all('_set_native_app_mode')
        native.start()
        self.addCleanup(native.stop)
        self.addCleanup(self.module.set_dark, False)

    @staticmethod
    def lightness(color_text):
        from PyQt5.QtGui import QColor
        return QColor(color_text).lightnessF()

    def icon_lightness(self, icon):
        image = icon.pixmap(24, 24).toImage()
        values = [image.pixelColor(x_pos, y_pos) for y_pos in range(image.height()) for x_pos in range(image.width())]
        opaque = [color.lightnessF() for color in values if color.alpha() > 128]
        self.assertTrue(opaque)
        return sum(opaque) / len(opaque)

    def test_stylesheets_convert_by_role_and_restore_light(self):
        """背景转深、文字转浅、边框变暗；强调色按钮、白色按钮文字和选区色不变；切回浅色恢复原样式与原控件风格。

        场景：控件用 bind_style 设置浅色样式表后切换深色，再切回浅色。
        """
        import re
        from PyQt5.QtWidgets import QWidget
        css = ("QWidget { background: #ffffff; color: #202020; border: 1px solid #d0d0d0;"
               " selection-background-color: #0078d4; } QPushButton { background: #1976D2; color: white; }")
        widget = QWidget()
        self.addCleanup(widget.deleteLater)
        original_style = self.app.style().objectName()
        self.module.bind_style(widget, css)
        self.assertEqual(widget.styleSheet(), css)
        self.assertTrue(self.module.set_dark(True))
        self.assertFalse(self.module.set_dark(True))
        dark = widget.styleSheet()
        values = dict(re.findall(r'(?<=[{;])\s*(background|color|border): ([^;]+);', dark.split('}')[0]))
        self.assertLess(self.lightness(values['background']), 0.25)
        self.assertGreater(self.lightness(values['color']), 0.75)
        self.assertLess(self.lightness(values['border'].split()[-1]), 0.5)
        self.assertIn('selection-background-color: #0078d4', dark)
        self.assertIn('QPushButton { background: #1976D2; color: white; }', dark)
        self.assertEqual(self.app.style().objectName(), 'fusion')
        self.assertTrue(self.module.set_dark(False))
        self.assertEqual(widget.styleSheet(), css)
        self.assertEqual(self.app.style().objectName(), original_style)

    def test_gray_variant_is_lighter_than_dark_and_switches_independently(self):
        """灰色主题仍属深色，但背景比深色主题更亮；深色与灰色之间切换视为变化，切回浅色复原。"""
        self.assertTrue(self.module.resolve_dark('gray'))
        self.assertTrue(self.module.resolve_gray('gray'))
        self.assertFalse(self.module.resolve_gray('dark'))
        self.module.set_dark(True)
        dark_bg = self.lightness(self.module.bg('#ffffff'))
        self.assertTrue(self.module.set_dark(True, gray=True))
        self.assertFalse(self.module.set_dark(True, gray=True))
        self.assertTrue(self.module.is_dark() and self.module.is_gray())
        gray_bg = self.lightness(self.module.bg('#ffffff'))
        self.assertGreater(gray_bg, dark_bg + 0.05)
        self.assertLess(gray_bg, 0.35)
        self.assertTrue(self.module.set_dark(False))
        self.assertFalse(self.module.is_gray())
        self.assertEqual(self.module.bg('#ffffff'), '#ffffff')

    def test_tool_icons_retint_except_on_always_light_buttons(self):
        """深色主题下工具栏线条图标改为浅色；通知等始终白底的按钮（tone='dark'）保持深色图标；切回浅色复原。"""
        from PyQt5.QtWidgets import QToolButton, QStyle
        toolbar, toast = QToolButton(), QToolButton()
        for button in (toolbar, toast):
            self.addCleanup(button.deleteLater)
        self.module._set_tool_icon(toolbar, 'go-previous', QStyle.SP_ArrowBack, 24)
        self.module._set_tool_icon(toast, 'window-close', QStyle.SP_TitleBarCloseButton, 24, tone='dark')
        self.assertLess(self.icon_lightness(toolbar.icon()), 0.3)
        self.module.set_dark(True)
        self.assertGreater(self.icon_lightness(toolbar.icon()), 0.6)
        self.assertLess(self.icon_lightness(toast.icon()), 0.3)
        self.module.set_dark(False)
        self.assertLess(self.icon_lightness(toolbar.icon()), 0.3)

    def test_title_bar_follows_theme_for_framed_windows_only(self):
        """有系统标题栏的窗口随主题设置深色标题栏，无边框窗口不处理；已是目标状态时不重复调用。"""
        from PyQt5.QtWidgets import QDialog, QWidget
        dialog, frameless = QDialog(), QWidget(None, Qt.FramelessWindowHint)
        for widget in (dialog, frameless):
            widget.winId()
            self.addCleanup(widget.deleteLater)
        with patch_all('_set_dwm_dark', return_value=True) as dwm:
            self.module.apply_window_frame(dialog)
            dwm.assert_not_called()
            self.module.set_dark(True)
            dwm.reset_mock()
            self.module.apply_window_frame(dialog)
            self.module.apply_window_frame(frameless)
            self.module.apply_window_frame(dialog)
            dwm.assert_called_once_with(int(dialog.winId()), True)
            self.module.set_dark(False)
            dwm.reset_mock()
            self.module.apply_window_frame(dialog)
            dwm.assert_called_once_with(int(dialog.winId()), False)

    def test_theme_switch_rebuilds_views_and_follows_windows_setting(self):
        """跟随系统时按 Windows 设置切换：重建 Shell 视图、重绘聊天、丢弃带旧配色的 Git 摘要；无变化时不重复处理。

        浅色/深色为固定模式，不响应系统设置变化；跟随系统时系统设置变化消息去抖后再检查。
        """
        from PyQt5.QtCore import QObject
        main = self.module.MainWindow
        names = ('apply_theme_config', '_rebuild_shell_views_for_theme', '_schedule_system_theme_check')
        host = type('ThemeHost', (QObject,), {name: getattr(main, name) for name in names})()
        self.addCleanup(host.deleteLater)
        pane = Mock(_git_status_cache={'path': 'C:\\work'})
        stack = Mock()
        stack.count.return_value = 1
        stack.widget.return_value = pane
        host.config = {'theme': 'system'}
        host._all_groups = lambda: [(None, stack)]
        host.get_current_tab_widget = host.get_active_pane = lambda: pane
        host.chat_panel = Mock()
        for name in ('_apply_window_palettes', 'apply_tab_group_markers_config', '_update_resource_usage_display'):
            setattr(host, name, Mock())
        with patch_all('system_prefers_dark', return_value=True), \
                patch_all('_shell_file_operation_window_open', return_value=False):
            self.assertTrue(host.apply_theme_config())
            self.assertTrue(self.module.is_dark())
            self.assertFalse(host.apply_theme_config())
        pane.rebuild_shell_view.assert_called_once_with()
        host.chat_panel.apply_theme.assert_called_once_with()
        host.apply_tab_group_markers_config.assert_called_once_with()
        self.assertIsNone(pane._git_status_cache)
        host._schedule_system_theme_check()
        self.assertTrue(host._system_theme_timer.isActive())
        host._system_theme_timer.stop()
        host.config['theme'] = 'light'
        del host._system_theme_timer
        host._schedule_system_theme_check()
        self.assertFalse(hasattr(host, '_system_theme_timer'))
        with patch_all('_shell_file_operation_window_open', return_value=False):
            self.assertTrue(host.apply_theme_config())
        self.assertFalse(self.module.is_dark())

    def test_shell_view_rebuilt_only_when_colors_are_stale(self):
        """原生视图按创建时的深浅色记录判断是否需要重建；需要时销毁并在原路径重新导航，不写历史。"""
        explorer = Mock(spec=self.module.IExplorerBrowserWidget)
        explorer._init_ok = True
        explorer._created_dark = False
        explorer.hibernate.return_value = True
        tab = types.SimpleNamespace(explorer=explorer, current_path='C:\\work', isVisible=lambda: True,
                                    navigate_to=Mock(), _hide_loading_indicator=Mock(), _nav_in_progress=True)
        rebuild = self.module.FileExplorerTab.rebuild_shell_view
        self.assertFalse(rebuild(tab))
        explorer.hibernate.assert_not_called()
        with patch_all('_dark', True):
            self.assertTrue(rebuild(tab))
        explorer.hibernate.assert_called_once_with('C:\\work')
        tab.navigate_to.assert_called_once_with('C:\\work', is_shell=False, add_to_history=False)
        self.assertFalse(tab._nav_in_progress)

    def test_theme_setting_defaults_to_system(self):
        """配置缺省或取值无效时为跟随系统；设置窗口显示已保存的主题。"""
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / 'config.json'
            for stored, expected in (({'theme': 'neon'}, 'system'), ({'theme': 'dark'}, 'dark'), ({}, 'system')):
                path.write_text(json.dumps(stored), encoding='utf-8')
                self.assertEqual(self.module.ConfigStore(path).load()['theme'], expected)
        dialog = self.module.SettingsDialog({'theme': 'light'})
        self.addCleanup(dialog.deleteLater)
        self.assertEqual(dialog.theme_combo.currentData(), 'light')
        choices = [dialog.theme_combo.itemData(i) for i in range(dialog.theme_combo.count())]
        self.assertEqual([choice for choice in choices if choice], list(self.module.THEME_MODES))

    def test_explorer_themes_are_selectable_and_persisted(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / 'config.json'
            for theme_id in ('explorer_light', 'explorer_dark'):
                with self.subTest(theme=theme_id):
                    path.write_text(json.dumps({'theme': theme_id}), encoding='utf-8')
                    config = self.module.ConfigStore(path).load()
                    self.assertEqual(config['theme'], theme_id)
                    dialog = self.module.SettingsDialog(config)
                    self.addCleanup(dialog.deleteLater)
                    self.assertEqual(dialog.theme_combo.currentData(), theme_id)
                    self.module.set_theme(theme_id)
                    self.assertEqual(self.module.current_theme_id(), theme_id)
                    self.assertEqual(self.module.is_dark(), theme_id == 'explorer_dark')
                    self.assertNotEqual(self.module.color('tab-active-outline'), '#f04438')

    @staticmethod
    def contrast(first, second):
        def luminance(color):
            channels = [value / 12.92 if value <= 0.03928 else ((value + 0.055) / 1.055) ** 2.4
                        for value in (color.redF(), color.greenF(), color.blueF())]
            return 0.2126 * channels[0] + 0.7152 * channels[1] + 0.0722 * channels[2]
        high, low = sorted((luminance(first), luminance(second)), reverse=True)
        return (high + 0.05) / (low + 0.05)

    def solid(self, token, under):
        """令牌颜色叠在 under 令牌上的实际显示色（处理带透明度的 VS Code 颜色）。"""
        from PyQt5.QtGui import QColor
        top, base = self.module.qcolor(token), self.module.qcolor(under)
        alpha = top.alphaF()
        return QColor(*(round(getattr(top, name)() * alpha + getattr(base, name)() * (1 - alpha))
                        for name in ('red', 'green', 'blue')))

    def test_every_color_theme_switches_and_keeps_text_readable(self):
        """每个颜色主题都能切换：@令牌填入样式表、深浅色与图标色正确；主要文字满足 WCAG AA 对比度。"""
        from PyQt5.QtWidgets import QWidget
        widget = QWidget()
        self.addCleanup(widget.deleteLater)
        self.module.bind_style(widget, 'QWidget { background: @editor-bg; color: @fg; border: 1px solid #d0d0d0; }')
        pairs = (('fg', 'editor-bg', 4.5), ('tab-active-fg', 'tab-active-bg', 4.5),
                 ('statusbar-fg', 'statusbar-bg', 4.5), ('statusbar-emphasis-fg', 'statusbar-bg', 4.5),
                 ('titlebar-fg', 'titlebar-bg', 4.5),
                 ('menu-fg', 'menu-bg', 4.5), ('menu-selection-fg', 'menu-selection-bg', 4.5),
                 ('widget-fg', 'widget-bg', 4.5), ('list-active-fg', 'list-active-bg', 4.5),
                 ('input-fg', 'input-bg', 4.5), ('tooltip-fg', 'tooltip-bg', 4.5),
                 ('tab-inactive-fg', 'tab-inactive-bg', 3.0), ('fg-muted', 'editor-bg', 3.0),
                 ('tab-separator', 'tab-inactive-bg', 1.8))
        for theme_id in self.module.THEME_MODES[1:]:
            with self.subTest(theme=theme_id):
                self.module.set_theme(theme_id)
                self.assertEqual(self.module.current_theme_id(), theme_id)
                css = widget.styleSheet()
                self.assertNotIn('@', css)
                self.assertIn(self.module.color('editor-bg'), css)
                theme = self.module._THEMES[theme_id]
                self.assertEqual(self.module.is_dark(), theme.dark)
                self.assertEqual(self.app.style().objectName() == 'fusion', not theme.native_style)
                self.assertEqual(self.module.icon_color() is None, theme_id in ('light', 'light_plus'))
                for text, background, minimum in pairs:
                    shown = self.solid(background, 'widget-bg')
                    self.assertGreaterEqual(self.contrast(self.module.qcolor(text), shown), minimum,
                                            f'{text} on {background}')
        self.module.set_theme('light')
        self.assertEqual(widget.styleSheet(), 'QWidget { background: #ffffff; color: #3b3b3b; border: 1px solid #d0d0d0; }')

    def test_titlebar_status_colors_are_readable_in_every_theme(self):
        from tabexplorer import theme

        original = theme.current_theme_id()
        try:
            for theme_id in theme.THEME_MODES[1:]:
                theme.set_theme(theme_id)
                for value in (theme.color('link-fg'), *(theme.fg(c) for c in
                              ('#2e7d32', '#d32f2f', '#f9a825', '#e67700'))):
                    with self.subTest(theme=theme_id, color=value):
                        self.assertGreaterEqual(
                            theme._contrast(theme.titlebar_text(value), theme.color('titlebar-bg')), 4.5)
        finally:
            theme.set_theme(original)

    def test_resource_chip_colors_are_readable_in_every_theme(self):
        from tabexplorer import theme

        original = theme.current_theme_id()
        try:
            for theme_id in theme.THEME_MODES[1:]:
                theme.set_theme(theme_id)
                background = theme.color('resource-chip-bg')
                for value in (theme.color('titlebar-fg'), theme.fg('#e67700'), theme.fg('#d32f2f')):
                    with self.subTest(theme=theme_id, color=value):
                        self.assertGreaterEqual(
                            theme._contrast(theme.titlebar_text(value, background), background), 4.5)
        finally:
            theme.set_theme(original)

    def test_literal_colors_follow_theme_tint_and_contrast(self):
        """字面颜色按主题换算：带色调主题的白底变为主题底色，高对比度主题的边框改为对比色，Light+ 保持原样。"""
        from PyQt5.QtGui import QColor
        for theme_id in ('solarized_dark', 'solarized_light', 'monokai', 'monokai_black', 'one_dark_pro',
                         'github_dark', 'dark'):
            with self.subTest(theme=theme_id):
                self.module.set_theme(theme_id)
                converted, editor = QColor(self.module.bg('#ffffff')), self.module.qcolor('editor-bg')
                self.assertLessEqual(max(abs(converted.red() - editor.red()), abs(converted.green() - editor.green()),
                                         abs(converted.blue() - editor.blue())), 3)
        self.module.set_theme('hc_dark')
        self.assertEqual(self.module.line('#d0d0d0'), '#6fc3df')
        self.assertGreater(QColor(self.module.fg('#666666')).lightnessF(), 0.8)
        self.module.set_theme('hc_light')
        self.assertEqual(self.module.line('#e0e0e0'), '#0f4a85')
        self.assertLess(QColor(self.module.fg('#666666')).lightnessF(), 0.25)
        self.module.set_theme('light_plus')
        self.assertEqual(self.module.qss('QLabel { color: #666; background: #f0f0f0; }'),
                         'QLabel { color: #666; background: #f0f0f0; }')

    def test_view_tint_matches_theme_background_over_native_view(self):
        """原生视图的叠色：灰色仍为 17% 白；Monokai、One Dark Pro、Solarized 叠加后接近主题底色，其余主题不叠色。"""
        native = {True: (25, 25, 25), False: (255, 255, 255)}
        self.module.set_theme('gray')
        self.assertEqual(self.module.view_tint().getRgb(), (255, 255, 255, 43))
        for theme_id in self.module.THEME_MODES[1:]:
            with self.subTest(theme=theme_id):
                self.module.set_theme(theme_id)
                tint = self.module.view_tint()
                if theme_id not in ('gray', 'monokai', 'one_dark_pro', 'solarized_dark', 'solarized_light'):
                    self.assertIsNone(tint)
                    continue
                alpha = tint.alphaF()
                self.assertLessEqual(alpha, 0.33)
                blended = [channel * alpha + base * (1 - alpha) for channel, base in
                           zip((tint.red(), tint.green(), tint.blue()), native[self.module.is_dark()])]
                editor = self.module.qcolor('editor-bg')
                tolerance = 20 if theme_id == 'solarized_dark' else 3
                for value, wanted in zip(blended, (editor.red(), editor.green(), editor.blue())):
                    self.assertLessEqual(abs(value - wanted), tolerance)

    def test_status_text_uses_statusbar_color_on_accent_bar(self):
        """Dark+/Light+ 的状态栏是蓝底：Git 摘要等彩色文字改用状态栏前景色；其他主题仍按主题换算颜色。"""
        self.module.set_theme('dark_plus')
        self.assertEqual(self.module.status_color('#d32f2f'), self.module.color('statusbar-fg'))
        self.module.set_theme('dark')
        self.assertEqual(self.module.status_color('#d32f2f'), self.module.fg('#d32f2f'))
        self.module.set_theme('light')
        self.assertEqual(self.module.status_color('#d32f2f'), '#d32f2f')

    def test_monokai_black_uses_monokai_accents_on_black(self):
        """Monokai Black：纯黑底配 Monokai 原色，彩色文字（Git 摘要、提示）换成色板中色相最近的颜色。

        场景：切换到 Monokai Black 后检查界面令牌与字面颜色换算；灰色和浅色文字、其他主题不受色板影响。
        """
        from PyQt5.QtGui import QColor
        self.module.set_theme('monokai_black')
        tokens = {'editor-bg': '#000000', 'chrome-border': '#242524', 'tab-active-bg': '#000000',
                  'tab-active-fg': '#f8f8f2',
                  'tab-active-border-top': '#f92672', 'tab-separator': '#fd971f', 'window-border': '#fd971f',
                  'crumb-active-fg': '#a6e22e', 'crumb-separator-fg': '#f92672',
                  'statusbar-emphasis-fg': '#66d9ef', 'picker-group-fg': '#66d9ef', 'list-highlight-fg': '#fd971f',
                  'selection-bg': '#203561', 'list-active-bg': '#203561', 'menu-selection-bg': '#203561'}
        for token, expected in tokens.items():
            self.assertEqual(self.module.color(token), expected, token)
        self.assertIsNone(self.module.view_tint())
        snapped = {'#2e7d32': '#a6e22e', '#d32f2f': '#f92672', '#f9a825': '#fd971f', '#e67700': '#fd971f',
                   '#1976D2': '#66d9ef', '#7b1fa2': '#ae81ff'}
        for literal, expected in snapped.items():
            self.assertEqual(self.module.fg(literal), expected, literal)
        self.assertEqual(self.module.status_color('#2e7d32'), '#a6e22e')
        self.assertEqual(self.module.qss('QLabel { color: #d32f2f; }'), 'QLabel { color: #f92672; }')
        gray = QColor(self.module.fg('#666666'))
        self.assertTrue(gray.red() == gray.green() == gray.blue())
        self.assertEqual(self.module.fg('#ffcdd2'), '#ffcdd2')
        for theme_id in self.module.THEME_MODES[1:]:
            if theme_id == 'monokai_black':
                continue
            with self.subTest(theme=theme_id):
                self.module.set_theme(theme_id)
                self.assertNotIn(self.module.fg('#2e7d32'), snapped.values())
                self.assertEqual(self.module.color('crumb-separator-fg'), self.module.color('crumb-fg'))

    def test_window_border_follows_theme_on_windows_11(self):
        """Windows 11 系统窗口边框：Monokai Black 设为橙色，切到其他主题恢复系统默认；Windows 10 不设置边框色。

        场景：替换 DwmSetWindowAttribute 记录写入的属性与颜色（34 为 DWMWA_BORDER_COLOR）。
        """
        import ctypes
        from PyQt5.QtWidgets import QDialog
        dialog = QDialog()
        dialog.winId()
        self.addCleanup(dialog.deleteLater)
        calls = []

        def record(_hwnd, attribute, value, _size):
            calls.append((attribute, value._obj.value))
            return 0

        with patch.object(ctypes.windll.dwmapi, 'DwmSetWindowAttribute', side_effect=record):
            with patch_all('_windows_build', return_value=22631):
                self.module.set_theme('monokai_black')
                self.assertEqual(dict(self.module._dwm_frame_colors())[34], 0x001F97FD)
                self.module.apply_window_frame(dialog)
                self.assertIn((34, 0x001F97FD), calls)
                calls.clear()
                self.module.set_theme('dark')
                self.module.apply_window_frame(dialog)
                self.assertIn((34, 0xFFFFFFFF), calls)
                self.assertNotIn((34, 0x001F97FD), calls)
            calls.clear()
            with patch_all('_windows_build', return_value=19045):
                self.module.set_theme('monokai_black')
                self.module.apply_window_frame(dialog, force=True)
                self.assertNotIn(34, [attribute for attribute, _value in calls])

    def test_fusion_controls_draw_theme_border_color(self):
        """深色主题下 Fusion 绘制的输入框、按钮、勾选框、数字框、下拉框和多行输入框都按 control-border 描外框。

        Monokai Black 为 Monokai 注释色，在对话框各种底色上对比度 ≥3:1，样式表里的浅灰边框也换成它；
        获得焦点用 focus-border，禁用变淡；深色主题用各自的 input-border，浅色 Fusion 主题保留 Fusion 自己的外框。
        """
        from PyQt5.QtGui import QColor
        from PyQt5.QtWidgets import (QCheckBox, QComboBox, QLineEdit, QPlainTextEdit, QPushButton, QSpinBox,
                                     QStyle, QStyleOption)
        self.module.set_theme('monokai_black')
        self.assertEqual(self.app.style().objectName(), 'fusion')
        self.assertIsInstance(self.app.style(), self.module._ControlBorderStyle)
        border = self.module.color('control-border')
        self.assertEqual(border, '#75715e')
        for background in ('palette-window', 'palette-base', 'palette-button', 'input-bg', 'widget-bg'):
            self.assertGreaterEqual(self.module._contrast(border, self.module.color(background)), 3.0, background)
        self.assertEqual(self.module.line('#d0d0d0'), border)
        self.assertEqual(self.module.qss('QFrame { border: 1px solid #c0c0c0; }'), f'QFrame {{ border: 1px solid {border}; }}')

        def border_pixels(widget, color=border):
            target = QColor(color)
            image = widget.grab().toImage()
            return sum(1 for y_pos in range(image.height()) for x_pos in range(image.width())
                       if sum(abs(a - b) for a, b in zip(image.pixelColor(x_pos, y_pos).getRgb()[:3],
                                                          target.getRgb()[:3])) <= 12)

        editable = QComboBox()
        editable.setEditable(True)
        widgets = {'checkbox': QCheckBox('option'), 'line edit': QLineEdit('text'), 'button': QPushButton('Apply'),
                   'spin box': QSpinBox(), 'combo box': QComboBox(), 'editable combo box': editable,
                   'plain text edit': QPlainTextEdit()}
        for name, widget in widgets.items():
            self.addCleanup(widget.deleteLater)
            widget.resize(widget.sizeHint())
            with self.subTest(widget=name):
                self.assertGreater(border_pixels(widget), 12)

        option = QStyleOption()
        option.state = QStyle.State_Enabled | QStyle.State_HasFocus
        self.assertEqual(self.module._control_outline(option, True), self.module.qcolor('focus-border'))
        option.state = QStyle.State_None
        dimmed = self.module._control_outline(option, True)
        self.assertEqual(dimmed.rgb(), self.module.qcolor('control-border').rgb())
        self.assertLess(dimmed.alphaF(), 0.5)

        self.module.set_theme('dark')
        self.assertEqual(self.module.color('control-border'), self.module.color('input-border'))
        self.assertGreater(border_pixels(widgets['checkbox'], self.module.color('control-border')), 12)
        self.module.set_theme('solarized_light')
        self.assertEqual(self.module.color('control-border'), '')
        self.module.set_theme('light')
        self.assertNotIsInstance(self.app.style(), self.module._ControlBorderStyle)

    def test_dark_themes_keep_active_tab_dark_with_red_outline(self):
        """原有主题的当前标签保留红框及主题底色，Explorer 主题使用中性色选中样式。"""
        for theme_id in self.module.THEME_MODES[1:]:
            with self.subTest(theme=theme_id):
                self.module.set_theme(theme_id)
                if theme_id not in ('explorer_light', 'explorer_dark'):
                    self.assertEqual(self.module.color('tab-active-outline'), '#f04438')
                if self.module.is_dark():
                    if theme_id != 'explorer_dark':
                        self.assertEqual(self.module.color('tab-active-bg'), self.module.color('editor-bg'))
                    self.assertEqual(self.module.color('tab-active-fg'), self.module.color('fg'))
                    self.assertEqual(self.module.color('tab-active-icon-fg'), self.module.color('fg'))
                else:
                    self.assertEqual(self.module.color('tab-active-bg'), self.module.color('editor-bg'))
                    self.assertEqual(self.module.color('tab-active-icon-fg'), '')

    def test_group_tab_tint_is_visible_on_dark_backgrounds(self):
        """标签分组色：深色主题加深底色（不低于原值，文字对比度当前标签 ≥4.5、其他 ≥3）；浅色主题保持 72/52。"""
        palette = ["#E57373", "#64B5F6", "#81C784", "#FFB74D", "#BA68C8",
                   "#4DB6AC", "#F06292", "#7986CB", "#AED581", "#FFD54F"]
        self.module.set_theme('light')
        self.assertEqual((self.module.group_tab_fill_alpha('#E57373', True),
                          self.module.group_tab_fill_alpha('#E57373', False)), (72, 52))
        for theme_id in [theme_id for theme_id in self.module.THEME_MODES[1:] if self.module._THEMES[theme_id].dark]:
            with self.subTest(theme=theme_id):
                self.module.set_theme(theme_id)
                colors = self.module._THEMES[theme_id].colors
                for active, base, minimum in ((True, 72, 4.5), (False, 52, 3.0)):
                    text = colors['tab-active-fg' if active else 'tab-inactive-fg'][:7]
                    under = colors['tab-active-bg' if active else 'tab-inactive-bg'][:7]
                    for group in palette:
                        alpha = self.module.group_tab_fill_alpha(group, active)
                        self.assertGreaterEqual(alpha, base)
                        if alpha > base:
                            shown = self.module._mix(under, group, alpha / 255.0)
                            self.assertGreaterEqual(self.module._contrast(text, shown), minimum, (group, active))
        self.module.set_theme('monokai_black')
        self.assertTrue(all(self.module.group_tab_fill_alpha(group, False) >= 76 for group in palette))

    def test_group_badges_keep_readable_text_for_all_themes(self):
        palette = ["#E57373", "#64B5F6", "#81C784", "#FFB74D", "#BA68C8",
                   "#4DB6AC", "#F06292", "#7986CB", "#AED581", "#FFD54F"]
        for theme_id in self.module.THEME_MODES[1:]:
            self.module.set_theme(theme_id)
            for color in palette:
                with self.subTest(theme=theme_id, color=color):
                    background, foreground = self.module.group_chip_colors(color)
                    self.assertGreaterEqual(self.module._contrast(background, foreground), 4.5)

    def test_group_badge_color_is_distinct_from_tab_bar(self):
        for theme_id in ('light', 'dark', 'monokai_black'):
            with self.subTest(theme=theme_id):
                self.module.set_theme(theme_id)
                background, _ = self.module.group_chip_colors('#64B5F6')
                minimum = 1.6 if theme_id == 'light' else 3.0
                self.assertGreater(self.module._contrast(background, self.module.color('tab-bar-bg')), minimum)

    def test_breadcrumb_separators_use_separator_color(self):
        """面包屑：分隔符用 crumb-separator-fg（Monokai Black 为粉色），当前段为绿色，其余段不带粉色；其他主题分隔符同普通段。

        场景：真实绘制地址栏 C:\\work\\project 并按命中区读取像素。
        """
        from PyQt5.QtGui import QColor
        bar = self.module.SimplePathBar()
        self.addCleanup(bar.deleteLater)
        bar.resize(480, 30)
        bar.set_path(r'C:\work\project')

        def count(theme_id):
            self.module.set_theme(theme_id)
            image = bar.grab().toImage()
            hits = {}
            for region in bar._display_regions:
                key = 'separator' if region['kind'] == 'separator' else (
                    'current' if region['is_current'] else 'segment')
                for x_pos in range(region['x0'], min(region['x1'], image.width())):
                    for y_pos in range(image.height()):
                        hue, sat, value, _alpha = QColor(image.pixel(x_pos, y_pos)).getHsvF()
                        if sat > 0.5 and value > 0.35:
                            color_name = 'pink' if hue >= 0.88 else 'green' if 0.18 <= hue <= 0.27 else 'other'
                            hits[(key, color_name)] = hits.get((key, color_name), 0) + 1
            return hits

        hits = count('monokai_black')
        self.assertGreater(hits.get(('separator', 'pink'), 0), 0)
        self.assertGreater(hits.get(('current', 'green'), 0), 0)
        self.assertEqual(hits.get(('segment', 'pink'), 0) + hits.get(('current', 'pink'), 0), 0)
        self.assertEqual(hits.get(('separator', 'green'), 0), 0)
        self.assertEqual(count('dark').get(('separator', 'pink'), 0), 0)


if __name__ == '__main__':
    unittest.main()
