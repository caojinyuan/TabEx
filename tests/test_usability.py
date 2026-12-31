"""Interaction tests with real Qt widgets and isolated application data."""

from contextlib import ExitStack
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch

from PyQt5.QtCore import Qt, QTimer
from PyQt5.QtGui import QFont
from PyQt5.QtTest import QTest
from PyQt5.QtWidgets import QAction, QApplication, QMenu, QWidget

from app_modules import app, patch_all
from tabexplorer.commands import CommandPalette, menu_commands


class CommandPaletteTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.qt = QApplication.instance() or QApplication([])

    def test_filter_keyboard_activation_and_disabled_explanation(self):
        dialog = CommandPalette()
        self.addCleanup(dialog.deleteLater)
        sync = QAction('Sync folders', dialog)
        sync.setEnabled(False)
        sync.setProperty('unavailable_reason', 'Open split view first')
        search = QAction('Search (Ctrl+F)', dialog)
        callback = Mock()
        search.triggered.connect(callback)
        dialog.set_commands([('Sync folders', sync), ('Search (Ctrl+F)', search)])
        dialog.show()
        dialog.query.setText('sync')
        dialog.choose_current()
        self.assertIsNone(dialog.selected_action)
        self.assertEqual(dialog.explanation.text(), 'Open split view first')
        dialog.query.setText('ctrl+f')
        QTest.keyClick(dialog.query, Qt.Key_Return)
        self.assertIs(dialog.selected_action, search)
        callback.assert_not_called()
        dialog.selected_action.trigger()
        callback.assert_called_once()

    def test_menu_recursion_and_checkable_action_use_original_action(self):
        menu = QMenu()
        self.addCleanup(menu.deleteLater)
        submenu = menu.addMenu('Workspace')
        action = submenu.addAction('Save')
        hidden = menu.addAction('Hidden')
        hidden.setVisible(False)
        menu.addSeparator()
        sync = menu.addAction('Sync')
        sync.setCheckable(True)
        entries = list(menu_commands(menu))
        self.assertEqual(entries, [('Workspace / Save', action), ('Sync', sync)])
        dialog = CommandPalette()
        self.addCleanup(dialog.deleteLater)
        dialog.set_commands(entries)
        QTest.keyClick(dialog.query, Qt.Key_Down)
        dialog.choose_current()
        dialog.selected_action.trigger()
        self.assertTrue(sync.isChecked())
        dialog.query.setText('nothing-matches')
        self.assertEqual(dialog.results.topLevelItemCount(), 0)
        self.assertTrue(dialog.explanation.text())

    def test_new_default_hotkey_yields_to_existing_user_binding(self):
        """新增命令的默认键（Ctrl+P）若已被用户分配给其他功能则让位；用户显式设置的按键保持不变。"""
        from tabexplorer.hotkeys import _hotkey_bindings
        self.assertEqual(_hotkey_bindings({})['quick_open'], 'Ctrl+P')
        bindings = _hotkey_bindings({'hotkey_bindings': {'frequent_dirs': 'Ctrl+P'}})
        self.assertEqual((bindings['frequent_dirs'], bindings['quick_open']), ('Ctrl+P', ''))
        bindings = _hotkey_bindings({'hotkey_bindings': {'quick_open': 'Ctrl+Alt+O'}})
        self.assertEqual(bindings['quick_open'], 'Ctrl+Alt+O')

    def test_fuzzy_match_highlights_words_and_prefers_contiguous_text(self):
        """连续子串优先于分散字符，词首加分；只在路径等附加文本中命中时可用但不高亮；任一词不中即排除。"""
        from tabexplorer.commands import fuzzy_match, split_hotkey
        self.assertEqual(fuzzy_match('sw', 'Save Workspace')[1], [0, 5])
        self.assertGreater(fuzzy_match('work', 'Save Workspace')[0], fuzzy_match('wsp', 'Save Workspace')[0])
        self.assertGreater(fuzzy_match('space', 'Space bar')[0], fuzzy_match('space', 'Workspace')[0])
        self.assertEqual(fuzzy_match('分屏 比较', '分屏对比与目录比较')[1], [0, 1, 7, 8])
        self.assertEqual(fuzzy_match('src', 'project', r'C:\work\src')[1], [])
        self.assertIsNone(fuzzy_match('xyz', 'Save Workspace'))
        self.assertEqual(split_hotkey('查找功能 (Ctrl+Shift+P)'), ('查找功能', 'Ctrl+Shift+P'))
        self.assertEqual(split_hotkey('目录差异比较...'), ('目录差异比较...', ''))

    def test_recent_commands_come_first_with_group_labels(self):
        """最近使用的命令排在最前并标出分组，其余命令保持原顺序；右侧显示从标签拆出的快捷键。"""
        from tabexplorer.commands import _ROLE_GROUP, _ROLE_KEYS
        dialog = CommandPalette()
        self.addCleanup(dialog.deleteLater)
        actions = [QAction(text, dialog) for text in ('Alpha', 'Beta (Ctrl+B)', 'Gamma')]
        dialog.set_commands([(action.text(), action) for action in actions], recent=['Gamma', 'Beta'])
        rows = [dialog.results.topLevelItem(index) for index in range(dialog.results.topLevelItemCount())]
        self.assertEqual([row.text(0) for row in rows], ['Gamma', 'Beta', 'Alpha'])
        groups = [row.data(0, _ROLE_GROUP) for row in rows]
        self.assertEqual(groups, [app.tr('最近使用'), None, app.tr('其他命令')])
        self.assertEqual(rows[1].data(0, _ROLE_KEYS), 'Ctrl+B')
        dialog.query.setText('gam')
        self.assertEqual(dialog.results.topLevelItem(0).text(0), 'Gamma')
        self.assertEqual(dialog.results.topLevelItemCount(), 1)

    def test_quick_open_prefixes_switch_between_files_commands_and_help(self):
        """快速打开：不带前缀查找标签/书签/目录，> 切到命令，? 显示用法并可一键切换；输入路径时首项为直接打开。"""
        opened = []
        entries = [{'group': 'tabs', 'label': 'src', 'description': r'C:\work\src', 'run': lambda: opened.append('src')},
                   {'group': 'bookmarks', 'label': 'Docs', 'description': r'D:\docs', 'run': lambda: opened.append('docs')}]
        dialog = CommandPalette(quick_open=lambda: entries, open_path=opened.append)
        self.addCleanup(dialog.deleteLater)
        command = QAction('Compare folders', dialog)
        dialog.set_commands([('Compare folders', command)])
        self.assertEqual(dialog.mode, 'files')
        self.assertEqual(dialog.results.topLevelItemCount(), 2)
        dialog.query.setText('docs')
        self.assertEqual(dialog.results.topLevelItem(0).text(0), 'Docs')
        dialog.choose_current()
        self.assertIs(dialog.selected_entry, entries[1])
        dialog.query.setText('>comp')
        self.assertEqual(dialog.mode, 'commands')
        self.assertEqual(dialog.results.topLevelItem(0).text(0), 'Compare folders')
        dialog.query.setText('?')
        self.assertEqual(dialog.mode, 'help')
        dialog.results.setCurrentItem(dialog.results.topLevelItem(1))
        dialog.choose_current()
        self.assertEqual(dialog.query.text(), '>')
        self.assertEqual(dialog.mode, 'commands')
        QTest.keyClick(dialog.query, Qt.Key_P, Qt.ControlModifier)
        self.assertEqual(dialog.mode, 'files')
        dialog.query.setText(r'C:\Windows')
        self.assertEqual(dialog.results.topLevelItem(0).text(0), app.tr('打开路径'))
        dialog.choose_current()
        dialog.selected_entry['run']()
        self.assertEqual(opened, [r'C:\Windows'])

    def test_theme_choices_preview_on_move_and_start_at_current_theme(self):
        """主题选择从当前主题开始；上下移动后预览所选主题，筛选只按主题名称。"""
        previewed = []
        dialog = CommandPalette()
        self.addCleanup(dialog.deleteLater)
        entries = [{'id': 'light', 'label': 'Light Modern', 'group': 'light'},
                   {'id': 'dark', 'label': 'Dark Modern', 'group': 'dark'},
                   {'id': 'monokai', 'label': 'Monokai', 'group': 'dark'}]
        dialog.set_theme_choices(entries, 'dark', previewed.append)
        dialog.show()
        self.assertEqual(dialog.mode, 'themes')
        self.assertEqual(dialog.results.currentItem().text(0), 'Dark Modern')
        QTest.keyClick(dialog.query, Qt.Key_Down)
        dialog._preview_current()
        self.assertEqual(previewed[-1], 'monokai')
        dialog.query.setText('light')
        self.assertEqual(dialog.results.topLevelItemCount(), 1)
        dialog.choose_current()
        self.assertEqual(dialog.selected_entry['id'], 'light')


class ContextControlsTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.qt = QApplication.instance() or QApplication([])

    def setUp(self):
        self.stack = ExitStack()
        self.addCleanup(self.stack.close)
        directory = self.stack.enter_context(tempfile.TemporaryDirectory())
        self.config = {'enable_explorer_monitor': False, 'enable_title_shortcuts': False,
                       'title_shortcuts': [], 'ai_chat': {'enabled': False, 'panel_visible': False},
                       'hotkeys': {'screenshot': False}}
        self.stack.enter_context(patch.object(app.MainWindow, 'load_config', return_value=self.config))
        for name in ('ensure_default_bookmarks', '_delayed_initialization', '_check_shortcuts',
                     '_start_shortcut_listener', '_maybe_auto_check_updates', 'save_config',
                     'save_session_snapshot', 'save_pinned_tabs', '_setup_window_icon', 'add_new_tab'):
            self.stack.enter_context(patch.object(app.MainWindow, name))
        manager = self.stack.enter_context(patch_all('BookmarkManager'))
        manager.return_value.get_tree.return_value = {
            'bookmark_bar': {'type': 'folder', 'children': [], 'id': '1'},
            'other': {'type': 'folder', 'children': [], 'id': '2'}}
        self.stack.enter_context(patch_all('get_app_data_path',
                                         side_effect=lambda *parts: os.path.join(directory, *parts)))
        self.window = app.MainWindow()
        self.window.server_socket = Mock()
        self.addCleanup(self.dispose_window)
        self.panes = []
        for tabs, content in self.window._all_groups():
            pane = QWidget()
            pane.current_path = directory
            pane.can_go_back = lambda: True
            pane.can_go_forward = lambda: False
            pane.path_bar = app.SimplePathBar(pane)
            content.addWidget(pane)
            tabs.addTab(QWidget(), 'folder')
            self.panes.append(pane)
        self.window.resize(1050, 650)
        self.window.show()
        self.qt.processEvents()

    def dispose_window(self):
        self.window.close()
        self.window.deleteLater()
        self.qt.processEvents()

    def test_feature_switch_controls_titlebar_button(self):
        self.config['ai_chat'] = {'enabled': True, 'panel_visible': False}
        for enabled in (False, True):
            with self.subTest(enabled=enabled), patch('tabexplorer.titlebar.ENABLE_AI_MCP', enabled):
                window = app.MainWindow()
                window.show()
                self.qt.processEvents()
                self.assertEqual(window.ai_chat_btn.isVisible(), enabled)
                window.close()
                window.deleteLater()
                self.qt.processEvents()

    def test_tab_widths_fit_group_chips_and_titles_in_both_panes(self):
        w = self.window
        w.resize(1800, 650)
        w._activate_split_layout()
        for tabs, content in w._all_groups():
            first = content.widget(0)
            first.bookmark_group_color = '#64B5F6'
            first.tab_group_name = 'Work'
            first.tab_group_collapsed = True
            for color, name, collapsed in (
                    ('#64B5F6', 'Work', True), ('#F4A261', 'Other', False), ('', '', False)):
                pane = QWidget()
                pane.current_path = 'src'
                pane.bookmark_group_color = color
                pane.tab_group_name = name
                pane.tab_group_collapsed = collapsed
                content.addWidget(pane)
                tabs.addTab(QWidget(), 'src')
            for index in range(tabs.count()):
                tabs.setTabText(index, 'src')
            w._apply_tab_grouping_for_pane(tabs)
            self.qt.processEvents()
            bar = tabs.tabBar()
            self.assertFalse(bar.expanding())
            collapsed, expanded, plain = (bar.tabRect(i).width() for i in (0, 2, 3))
            self.assertFalse(bar.isTabVisible(1))
            self.assertGreaterEqual(collapsed, expanded)
            for index in (0, 2, 3):
                self.assertEqual(bar.tabRect(index).width(), bar.tabSizeHint(index).width())
                self.assertGreaterEqual(bar.tabRect(index).width(), round(120 * w.dpi_scale))
            self.assertEqual(plain, round(120 * w.dpi_scale))
            for index in (0, 2, 3):
                self.assertGreater(bar.tabButton(index, bar.RightSide).width(), 0)
                self.assertTrue(bar.tabRect(index).contains(bar.tabButton(index, bar.RightSide).geometry()))
            first.tab_group_name = 'A much longer group name'
            w._apply_tab_grouping_for_pane(tabs)
            self.qt.processEvents()
            self.assertGreater(bar.tabRect(0).width(), collapsed)
            renamed_width = bar.tabRect(0).width()
            self.assertIn('A much longer group name', bar.tabButton(0, bar.LeftSide).text())
            first.tab_group_collapsed = False
            w._apply_tab_grouping_for_pane(tabs)
            self.qt.processEvents()
            self.assertTrue(bar.isTabVisible(1))
            self.assertLessEqual(bar.tabRect(0).width(), renamed_width)
            first.tab_group_name = ''
            first.tab_group_collapsed = True
            w._apply_tab_grouping_for_pane(tabs)
            self.qt.processEvents()
            self.assertIsNotNone(bar.tabButton(0, bar.LeftSide))
            self.assertGreaterEqual(bar.tabSizeHint(0).width(), round(120 * w.dpi_scale))
            tabs.setTabText(3, 'x' * 200)
            self.qt.processEvents()
            self.assertEqual(bar.tabSizeHint(3).width(), round(120 * w.dpi_scale))

    def test_address_bar_uses_larger_font_in_display_and_edit_modes(self):
        bar = self.panes[0].path_bar
        self.assertGreater(bar.font().pointSizeF(), QApplication.font().pointSizeF())
        self.assertEqual(bar._font.toString(), bar.font().toString())
        self.assertEqual(bar._edit.font().toString(), bar.font().toString())
        bar.resize(500, 36)
        bar.set_path(r'C:\work\project')
        bar.show()
        self.qt.processEvents()
        self.assertTrue(bar._display_regions)
        self.assertLessEqual(bar.fontMetrics().height(), bar._box_rect().height())
        bar.enter_edit_mode()
        self.assertEqual(bar._edit.font().toString(), bar.font().toString())
        bar.set_pane_active(True, True)
        self.assertEqual(bar._edit.font().toString(), bar.font().toString())
        bar.exit_edit_mode()

    def test_search_has_one_visible_entry_in_each_layout(self):
        w = self.window
        w._sync_single_pane_pathbar()
        self.assertFalse(w._single_pathbar_slot.isHidden())
        self.assertTrue(w.search_button.isHidden())
        commands = [action for _, action in w._palette_commands(w) if action.property('command_id') == 'search']
        self.assertEqual(len(commands), 1)
        self.assertTrue(commands[0].isEnabled())
        w._activate_split_layout()
        self.assertTrue(w._single_pathbar_slot.isHidden())
        self.assertFalse(w.search_button.isHidden())
        w._teardown_split_group()
        self.assertFalse(w._single_pathbar_slot.isHidden())
        self.assertTrue(w.search_button.isHidden())

    def test_cmd_and_powershell_keep_their_titlebar_icons(self):
        w = self.window
        self.config['pinned_title_tools'] = []
        for preferred in ('cmd', 'powershell', 'git-bash'):
            with self.subTest(preferred=preferred), patch.object(w, 'get_preferred_terminal_tool', return_value=preferred):
                w.apply_title_tool_visibility()
                for button in (w.cmd_button, w.powershell_button):
                    self.assertFalse(button.isHidden())
                    self.assertFalse(button.icon().isNull())
                self.assertEqual(w.git_bash_button.isHidden(), preferred != 'git-bash')
                self.assertTrue(w.calculator_button.isHidden())

    def test_split_action_state_scope_and_disable_reason(self):
        w = self.window
        w._refresh_context_actions()
        self.assertTrue(w.split_controls.isHidden())
        self.assertFalse(w.sync_browse_action.isEnabled())
        self.assertTrue(w.sync_browse_action.property('unavailable_reason'))
        w._activate_split_layout()
        w._active_pane = self.panes[1]
        w.update_navigation_buttons()
        self.assertFalse(w.split_controls.isHidden())
        self.assertTrue(w.sync_browse_action.isEnabled())
        self.assertIn(app.tr('右侧'), w.search_button.toolTip())
        self.assertIn(app.tr('右侧'), w.cmd_button.toolTip())
        w.sync_browse_button.click()
        self.assertTrue(w._sync_browse)
        self.assertTrue(w.sync_browse_action.isChecked())
        self.assertEqual(w.sync_browse_button.text(), app.tr('同步导航：开'))
        w.sync_browse_action.trigger()
        self.assertFalse(w.sync_browse_button.isChecked())
        self.panes[1].current_path = 'shell:MyComputerFolder'
        w._refresh_context_actions()
        self.assertFalse(w.search_button.isEnabled())
        self.assertTrue(w.search_button.property('unavailable_reason'))
        w._teardown_split_group()
        self.assertTrue(w.split_controls.isHidden())
        self.assertFalse(w._sync_browse)

    def test_command_shortcut_and_menu_follow_custom_binding(self):
        w = self.window
        self.config['hotkey_bindings'] = {'command_palette': 'Ctrl+Alt+P', 'frequent_dirs': 'Ctrl+Alt+J'}
        w._apply_hotkey_bindings()
        self.assertIn('Ctrl+Alt+P', w.command_palette_action.text())
        self.assertIn('Ctrl+Alt+J', w.frequent_dirs_action.text())
        with patch.object(w, 'show_command_palette') as show:
            w.command_palette_action.trigger()
            show.assert_called_once()
            show.reset_mock()
            self.assertTrue(w._run_shortcut(ord('P'), True, False, True))
            show.assert_called_once()
        self.config['hotkeys']['command_palette'] = False
        self.config['hotkeys']['search'] = False
        w._apply_hotkey_bindings()
        self.assertNotIn('Ctrl+Alt+P', w.command_palette_action.text())
        self.assertNotIn('Ctrl+F', w.search_button.toolTip())

    def test_registered_commands_cover_hotkeys_and_menu_actions(self):
        from tabexplorer.commands import COMMANDS_BY_ID, WINDOW_COMMANDS
        from tabexplorer.hotkeys import HOTKEY_COMMANDS

        w = self.window
        self.assertEqual(len(COMMANDS_BY_ID), len(WINDOW_COMMANDS))
        self.assertLessEqual({item[0] for item in HOTKEY_COMMANDS}, COMMANDS_BY_ID.keys())
        w._rebuild_external_tools_menu()
        for label, action in menu_commands(w.workspace_tools_menu):
            if action.isEnabled():
                self.assertIn(action.property('command_id'), COMMANDS_BY_ID, label)
        self.config['hotkey_bindings'] = {'search': 'Ctrl+E', 'folder_size': 'Ctrl+Alt+K'}
        w._apply_hotkey_bindings()
        self.assertIn('Ctrl+Alt+K', w.folder_size_action.text())
        with patch.object(w, 'show_search_dialog') as search:
            w.search_button.click()
            w.address_search_button.click()
            self.assertTrue(w._run_shortcut(ord('E'), True, False, False))
            self.assertEqual(search.call_count, 3)

    def test_palette_invokes_existing_menu_action_once(self):
        action = self.window.directory_compare_action
        action.triggered.disconnect()
        callback = Mock()
        action.triggered.connect(callback)

        def choose():
            dialog = next(widget for widget in QApplication.topLevelWidgets()
                          if isinstance(widget, CommandPalette) and widget.isVisible())
            dialog.query.setText('>' + app.tr('目录差异比较...'))
            dialog.choose_current()

        QTimer.singleShot(0, choose)
        self.window.show_command_palette()
        callback.assert_called_once()
        self.assertEqual(self.window.config['recent_commands'][0], 'directory_compare')

    def test_titlebar_hides_app_name_and_keeps_quick_open_shortcut(self):
        """主界面不显示标题文字；窗口标题和快速打开快捷键仍可用。"""
        w = self.window
        w._refresh_context_actions()
        w._update_window_title(self.panes[0].current_path)
        self.assertFalse(hasattr(w, 'title_label'))
        self.assertEqual(w.windowTitle(), f'TabEx v{app.APP_VERSION}')
        w.is_restoring = True
        w._update_window_title()
        self.assertEqual(w.windowTitle(), app.tr('{} - 窗口恢复中').format(f'TabEx v{app.APP_VERSION}'))
        w.is_restoring = False
        self.assertFalse(hasattr(w, 'command_center'))
        self.assertIn('Ctrl+P', w.quick_open_action.text())

    def test_titlebar_resources_and_active_pane_git_status(self):
        from tabexplorer.explorer_tab import FileExplorerTab
        from tabexplorer.status_tip import StatusTip
        from PyQt5.QtCore import QEvent
        from PyQt5.QtWidgets import QLabel

        w = self.window
        w.resize(1800, 650)
        left, right = self.panes
        left.current_path = r'C:\left'
        left._git_status_cache = {'path': left.current_path, 'result': StatusTip('left repo', rows=(('分支', 'main'),))}
        right.current_path = r'D:\right'
        right._git_status_cache = {'path': right.current_path, 'result': StatusTip('right repo')}
        w._activate_split_layout()
        w.set_active_pane_to_group(w.tab_widget)
        self.qt.processEvents()
        self.assertEqual(w.git_status_label.text(), '')
        self.assertFalse(w.git_status_label.icon().isNull())
        self.qt.sendEvent(w.git_status_label, QEvent(QEvent.Enter))
        self.assertEqual([item.text() for item in w.git_status_label._card.findChildren(QLabel)],
                         ['left repo', '分支', 'main'])
        branch = 'feature/' + 'W' * 120 + '-final'
        w.git_status_label.set_status_tip(StatusTip('left repo', rows=(('分支', branch),)))
        value = w.git_status_label._card.findChild(QLabel, 'value')
        self.assertIn('…', value.text())
        self.assertTrue(value.text().endswith('-final'))
        self.assertIn(branch, w.git_status_label.accessibleDescription())
        self.qt.sendEvent(w.git_status_label, QEvent(QEvent.Leave))
        self.assertTrue(w.resource_label.isHidden())
        left_without_resources = w.git_status_label.geometry().left()

        self.config['show_bottom_statusbar'] = False
        self.config['show_resource_usage_in_statusbar'] = True
        with patch('tabexplorer.mainwindow.get_system_cpu_percent', return_value=42), \
                patch('tabexplorer.mainwindow.get_system_memory_status', return_value=(4096, 8192, 50)):
            w.apply_resource_usage_config()
        self.qt.processEvents()
        self.assertFalse(w.resource_label.isHidden())
        self.assertEqual(w.resource_label.text(), '')
        self.assertFalse(w.resource_label.icon().isNull())
        self.qt.sendEvent(w.resource_label, QEvent(QEvent.Enter))
        values = [item.text() for item in w.resource_label._card.findChildren(QLabel)]
        self.assertEqual(values[:4], ['42%', 'CPU', '内存', '50%'])
        self.assertIn('4.0 / 8.0 GB', values)
        self.qt.sendEvent(w.resource_label, QEvent(QEvent.Leave))
        self.assertLess(w.resource_label.geometry().right(), w.git_status_label.geometry().left())
        self.assertGreater(w.git_status_label.geometry().left(), left_without_resources)

        w.set_active_pane_to_group(w.split_tab_widget)
        self.assertEqual(w.git_status_label.accessibleDescription(), 'right repo')
        left.main_window = w
        left._request_git_status_async = Mock()
        FileExplorerTab.update_explorer_status(left)
        self.assertEqual(w.git_status_label.accessibleDescription(), 'right repo')
        left._request_git_status_async.assert_called_once_with(left.current_path)

        right.current_path = 'shell:MyComputerFolder'
        w._refresh_context_actions()
        self.assertTrue(w.git_status_label.isHidden())
        right.current_path = r'D:\right'
        w._refresh_context_actions()
        self.assertEqual(w.git_status_label.accessibleDescription(), 'right repo')
        self.config['show_resource_usage_in_statusbar'] = False
        w.apply_resource_usage_config()
        self.qt.processEvents()
        self.assertTrue(w.resource_label.isHidden())
        self.assertFalse(w._resource_usage_timer.isActive())
        self.assertEqual(w.git_status_label.geometry().left(), left_without_resources)

    def test_resource_chips_track_thresholds_and_unavailable_data(self):
        from tabexplorer import theme

        w = self.window
        self.config['show_resource_usage_in_statusbar'] = True
        original_theme = theme.current_theme_id()
        self.addCleanup(theme.set_theme, original_theme)
        theme.set_theme('light')
        for value, warning, critical in ((74, False, False), (75, True, False), (90, True, True)):
            with self.subTest(value=value), \
                    patch('tabexplorer.mainwindow.get_system_cpu_percent', return_value=value), \
                    patch('tabexplorer.mainwindow.get_system_memory_status', return_value=(4096, 8192, value)):
                w.apply_resource_usage_config()
                tip = w.resource_label._tip
                self.assertEqual((tip.warning, tip.critical), (warning, critical))
                self.assertEqual(tip.title, f'{value}%')
                self.assertIn(f'内存 {value}%', w.resource_label.accessibleDescription())
                self.assertIn('4.0 / 8.0 GB', w.resource_label.accessibleDescription())
        with patch('tabexplorer.mainwindow.get_system_cpu_percent', return_value=15), \
                patch('tabexplorer.mainwindow.get_system_memory_status', return_value=(7782, 8192, 95)):
            w.apply_resource_usage_config()
            tip = w.resource_label._tip
            self.assertFalse(tip.warning or tip.critical)
            self.assertIn('内存', tip.critical_rows)
        with patch('tabexplorer.mainwindow.get_system_cpu_percent', return_value=None), \
                patch('tabexplorer.mainwindow.get_system_memory_status', return_value=None):
            w.apply_resource_usage_config()
        self.assertEqual(w.resource_label._tip.title, '--')
        self.assertIn('内存 --', w.resource_label.accessibleDescription())
        self.assertNotIn('GB', w.resource_label.accessibleDescription())
        from tabexplorer import i18n
        original_language = i18n._app_language
        try:
            i18n._set_app_language('en')
            with patch('tabexplorer.mainwindow.get_system_cpu_percent', return_value=27), \
                    patch('tabexplorer.mainwindow.get_system_memory_status', return_value=(4096, 8192, 50)):
                w.apply_resource_usage_config()
            self.assertIn('Mem 50%', w.resource_label.accessibleDescription())
            self.assertIn('Used / Total 4.0 / 8.0 GB', w.resource_label.accessibleDescription())
        finally:
            i18n._set_app_language(original_language)

    def test_clicking_memory_chip_shows_detailed_resource_popup_and_toggles(self):
        """点击顶部内存/CPU 标签弹出系统内存、本进程与 Top 8 进程详情弹窗，再次点击关闭。"""
        from PyQt5.QtTest import QTest
        from PyQt5.QtWidgets import QLabel, QTreeWidget
        w = self.window
        w.resize(1800, 650)
        self.config['show_resource_usage_in_statusbar'] = True
        with patch('tabexplorer.mainwindow.get_system_cpu_percent', return_value=33), \
                patch('tabexplorer.mainwindow.get_system_memory_status', return_value=(8192, 16384, 50)):
            w.apply_resource_usage_config()
        w.show()
        self.qt.processEvents()
        self.assertIn(app.tr('点击查看详细内存占用'), w.resource_label.accessibleDescription())

        mem_details = {
            'used_mb': 8192.0, 'avail_mb': 8192.0, 'total_mb': 16384.0, 'percent': 50,
            'commit_used_mb': 10240.0, 'commit_total_mb': 20480.0, 'commit_percent': 50,
        }
        top_procs = [
            {'name': 'chrome.exe', 'count': 6, 'working_set_mb': 2048.5, 'private_mb': 1800.0},
            {'name': 'TabEx.exe', 'count': 1, 'working_set_mb': 180.0, 'private_mb': 140.0},
        ]
        with patch('tabexplorer.mainwindow.get_system_memory_details', return_value=mem_details), \
                patch('tabexplorer.mainwindow.get_system_cpu_percent', return_value=33), \
                patch('tabexplorer.mainwindow.get_process_memory_usage_mb', return_value=180.0), \
                patch('tabexplorer.mainwindow.get_process_resources', return_value={
                    'commit_mb': 140.0, 'handles': 420, 'gdi_objects': 60, 'user_objects': 45}), \
                patch('tabexplorer.mainwindow.get_top_memory_processes', return_value=top_procs):
            QTest.mouseClick(w.resource_label, Qt.LeftButton)
            self.qt.processEvents()
            popup = getattr(w, '_resource_popup', None)
            self.assertIsNotNone(popup)
            self.assertTrue(popup.isVisible())
            labels_text = '\n'.join(lbl.text() for lbl in popup.findChildren(QLabel))
            self.assertIn('内存还可用 8.00 GB', labels_text)
            self.assertIn('已用 50%', labels_text)
            self.assertIn('已用 8.00 GB，共 16.00 GB', labels_text)
            self.assertIn('CPU 占用 33%', labels_text)
            self.assertNotIn('20.00 GB', labels_text)
            self.assertTrue(any('10.00 GB，上限 20.00 GB' in lbl.toolTip() for lbl in popup.findChildren(QLabel)))
            self.assertIn('180 MB', labels_text)
            self.assertIn('140 MB', labels_text)
            tree = popup.findChild(QTreeWidget)
            self.assertIsNotNone(tree)
            self.assertEqual(tree.topLevelItemCount(), 2)
            self.assertEqual(tree.topLevelItem(0).text(0), 'chrome.exe')
            self.assertEqual(tree.topLevelItem(0).text(1), '6')
            # 再次点击内存芯片关闭弹窗
            QTest.mouseClick(w.resource_label, Qt.LeftButton)
            self.qt.processEvents()
            self.assertIsNone(getattr(w, '_resource_popup', None))

        if os.name == 'nt':
            from tabexplorer.system import get_system_memory_details, get_top_memory_processes
            details = get_system_memory_details()
            self.assertIsNotNone(details)
            self.assertGreater(details['total_mb'], 0)
            self.assertGreaterEqual(details['commit_total_mb'], details['commit_used_mb'])
            procs = get_top_memory_processes(limit=5)
            self.assertTrue(procs)
            self.assertLessEqual(len(procs), 5)
            self.assertGreater(procs[0]['working_set_mb'], 0)

    def test_explorer_layout_has_no_bottom_statusbar(self):
        from tabexplorer.explorer_tab import FileExplorerTab

        class FakeBrowser(QWidget):
            def __init__(self, parent):
                super().__init__(parent)
                self.dynamicCall = Mock()
                for name in ('NavigateComplete2', 'navigationStarted', 'navigationFinished', 'navigationFailed'):
                    setattr(self, name, Mock())

        tab = FileExplorerTab(self.window, r'C:\work', defer_nav=True)
        self.addCleanup(tab.deleteLater)
        with patch('tabexplorer.explorer_tab._COMTYPES_AVAILABLE', True), \
                patch('tabexplorer.explorer_tab.IExplorerBrowserWidget', FakeBrowser), \
                patch('tabexplorer.explorer_tab.detect_notepad_plus_plus', return_value=None):
            tab.setup_ui()
        self.assertFalse(hasattr(tab, 'status_bar'))
        self.assertFalse(hasattr(tab, 'cancel_file_op_btn'))
        self.assertFalse(hasattr(tab, 'resource_label'))
        self.assertEqual(tab.blank.height(), 0)

    def test_folder_size_progress_and_cancel_use_titlebar(self):
        from PyQt5.QtCore import QObject, pyqtSignal

        class FakeWorker(QObject):
            progress = pyqtSignal(int, object)
            completed = pyqtSignal(int, int, object, list)

            def __init__(self, paths, parent):
                super().__init__(parent)
                self.interrupted = False

            def start(self):
                pass

            def isRunning(self):
                return True

            def requestInterruption(self):
                self.interrupted = True

        w = self.window
        with patch('tabexplorer.mainwindow.FolderSizeWorker', FakeWorker), \
                patch('tabexplorer.mainwindow._retain_thread_until_finished'), \
                patch('tabexplorer.mainwindow.show_toast') as toast:
            w.calculate_selected_folder_size()
            first = w._folder_size_worker
            self.assertFalse(w.folder_size_label.isHidden())
            first.progress.emit(12, 4096)
            self.assertIn('12', w.folder_size_label.text())
            w.calculate_selected_folder_size()
            self.assertTrue(first.interrupted)
            self.assertTrue(w.folder_size_label.isHidden())
            w.calculate_selected_folder_size()
            second = w._folder_size_worker
            first.completed.emit(1, 1, 5, [])
            self.assertIs(w._folder_size_worker, second)
            self.assertFalse(w.folder_size_label.isHidden())
            second.completed.emit(2, 1, 100, [])
            self.assertTrue(w.folder_size_label.isHidden())
            self.assertIsNone(w._folder_size_worker)
            self.assertEqual(toast.call_count, 2)

    def test_tab_list_removed_without_removing_search(self):
        w = self.window
        self.assertFalse(hasattr(w, 'tab_list_button'))
        commands = [label for label, _action in w._palette_commands(w)]
        self.assertNotIn(app.tr('查找标签'), commands)
        self.assertTrue(any(label.startswith(app.tr('搜索当前文件夹')) for label in commands))
        self.assertTrue(w.search_button.isEnabled())
        self.assertIn('Ctrl+P', w.quick_open_action.text())

    def test_titlebar_overflow_prioritizes_rightmost_controls(self):
        from tabexplorer.status_tip import StatusTip
        w = self.window
        self.config['show_resource_usage_in_statusbar'] = True
        with patch('tabexplorer.mainwindow.get_system_cpu_percent', return_value=42), \
                patch('tabexplorer.mainwindow.get_system_memory_status', return_value=(4096, 8192, 50)):
            w.apply_resource_usage_config()
        pane = self.panes[0]
        pane._git_status_cache = {'path': pane.current_path, 'result': StatusTip('long repository ' * 60)}
        w._update_git_status_display()
        w.resize(400, 650)
        self.qt.processEvents()
        self.assertIn('long repository', w.git_status_label.accessibleDescription())
        scroll = w.toolbar_scroll.horizontalScrollBar()
        self.assertGreater(scroll.maximum(), 0)
        self.assertEqual(scroll.value(), scroll.maximum())
        self.assertFalse(hasattr(w, 'toolbar_scroll_left'))
        self.assertFalse(hasattr(w, 'toolbar_scroll_right'))
        position = w.settings_button.mapTo(w.toolbar_scroll.viewport(), w.settings_button.rect().center())
        self.assertTrue(w.toolbar_scroll.viewport().rect().contains(position))
        w.folder_size_label.setText('very long folder progress ' * 20)
        w.folder_size_label.show()
        self.qt.processEvents()
        self.assertEqual(scroll.value(), scroll.maximum())
        self.assertTrue(w.toolbar_scroll.viewport().rect().contains(
            w.settings_button.mapTo(w.toolbar_scroll.viewport(), w.settings_button.rect().center())))
        w.ai_chat_btn.show()
        self.qt.processEvents()
        self.assertEqual(scroll.value(), scroll.maximum())
        self.assertTrue(w.toolbar_scroll.viewport().rect().contains(
            w.ai_chat_btn.mapTo(w.toolbar_scroll.viewport(), w.ai_chat_btn.rect().center())))
        w.folder_size_label.hide()
        self.qt.processEvents()
        self.assertEqual(scroll.value(), scroll.maximum())
        w.resize(1800, 650)
        self.qt.processEvents()
        self.assertLessEqual(w.git_status_label.width(), w.git_status_label.maximumWidth())
        self.assertEqual(scroll.maximum(), 0)

    def test_native_titlebar_hit_testing_and_maximized_geometry(self):
        w = self.window
        if not w._use_native_titlebar:
            self.skipTest('requires Windows Qt platform')
        import win32api
        import win32con
        import win32gui

        native = w._native_titlebar

        def verify_buttons():
            info = native._caption_info()
            origin = win32gui.ClientToScreen(native.hwnd, (0, 0))
            scale = w.devicePixelRatioF()
            gap = w.caption_button_space.mapTo(w, w.caption_button_space.rect().topLeft())
            self.assertLessEqual(origin[0] + round(gap.x() * scale), info.rects[2].left + 1)
            for index, expected in ((2, 8), (3, 9), (5, 20)):
                rect = info.rects[index]
                self.assertGreater(rect.right, rect.left)
                x, y = (rect.left + rect.right) // 2, (rect.top + rect.bottom) // 2
                packed = (x & 0xFFFF) | ((y & 0xFFFF) << 16)
                self.assertEqual(native.user32.SendMessageW(native.hwnd, 0x0084, 0, packed), expected)
            drag_space = w.titlebar_drag_space.mapTo(w, w.titlebar_drag_space.rect().center())
            x, y = origin[0] + round(drag_space.x() * scale), origin[1] + round(drag_space.y() * scale)
            packed = (x & 0xFFFF) | ((y & 0xFFFF) << 16)
            self.assertEqual(native.user32.SendMessageW(native.hwnd, 0x0084, 0, packed), 2)

        QTest.qWait(100)
        verify_buttons()
        monitors = win32api.EnumDisplayMonitors()
        for _monitor, _dc, bounds in monitors:
            win32gui.SetWindowPos(native.hwnd, 0, bounds[0] + 50, bounds[1] + 50, 0, 0,
                                  win32con.SWP_NOSIZE | win32con.SWP_NOZORDER | win32con.SWP_NOACTIVATE)
            QTest.qWait(50)
            verify_buttons()
        w.showMaximized()
        QTest.qWait(100)
        verify_buttons()
        work = win32api.GetMonitorInfo(win32api.MonitorFromWindow(
            native.hwnd, win32con.MONITOR_DEFAULTTONEAREST))['Work']
        client = win32gui.GetClientRect(native.hwnd)
        origin = win32gui.ClientToScreen(native.hwnd, (0, 0))
        self.assertEqual((*origin, origin[0] + client[2], origin[1] + client[3]), work)
        w.showMinimized()
        QTest.qWait(100)
        self.assertTrue(w.isMinimized())
        w.showMaximized()
        QTest.qWait(100)
        self.assertTrue(w.isMaximized())
        verify_buttons()

    def test_native_child_windows_pass_caption_hits_to_main_window(self):
        w = self.window
        if not w._use_native_titlebar:
            self.skipTest('requires Windows Qt platform')
        import win32gui
        from PyQt5.QtCore import QPoint

        w.resize(1400, 650)
        self.config['enable_title_shortcuts'] = True
        w.apply_title_shortcuts_config()
        gap = int(w.caption_button_space.winId())
        tools = int(w.titlebar_tools.winId())
        button = int(w.settings_button.winId())
        hint = int(w.title_shortcut_bar._hint_label.winId())
        QTest.qWait(100)
        native = w._native_titlebar

        def pack(x, y):
            return (x & 0xFFFF) | ((y & 0xFFFF) << 16)

        def screen_point(widget, point):
            pos = widget.mapTo(w, point)
            origin = win32gui.ClientToScreen(native.hwnd, (0, 0))
            scale = w.devicePixelRatioF()
            return pack(origin[0] + round(pos.x() * scale), origin[1] + round(pos.y() * scale))

        def verify():
            info = native._caption_info()
            for index, expected in ((2, 8), (3, 9), (5, 20)):
                rect = info.rects[index]
                point = pack((rect.left + rect.right) // 2, (rect.top + rect.bottom) // 2)
                self.assertEqual(native.user32.SendMessageW(gap, 0x0084, 0, point), -1)
                self.assertEqual(native.user32.SendMessageW(native.hwnd, 0x0084, 0, point), expected)
            blank = QPoint(15, w.titlebar_tools.height() // 2)
            self.assertIs(w.childAt(w.titlebar_tools.mapTo(w, blank)), w.titlebar_tools)
            point = screen_point(w.titlebar_tools, blank)
            self.assertEqual(native.user32.SendMessageW(tools, 0x0084, 0, point), -1)
            self.assertEqual(native.user32.SendMessageW(native.hwnd, 0x0084, 0, point), 2)
            point = screen_point(w.settings_button, w.settings_button.rect().center())
            self.assertEqual(native.user32.SendMessageW(button, 0x0084, 0, point), 1)
            point = screen_point(w.title_shortcut_bar._hint_label,
                                 w.title_shortcut_bar._hint_label.rect().center())
            self.assertEqual(native.user32.SendMessageW(hint, 0x0084, 0, point), 1)

        verify()
        blank = screen_point(w.titlebar_tools, QPoint(15, w.titlebar_tools.height() // 2))
        native.user32.SendMessageW(native.hwnd, 0x00A3, 2, blank)
        QTest.qWait(100)
        self.assertTrue(w.isMaximized())
        verify()
        w.add_new_tab.reset_mock()
        QTest.mouseClick(w.add_tab_button, Qt.LeftButton)
        w.add_new_tab.assert_called_once()
        w.showMinimized()
        QTest.qWait(100)
        w.showMaximized()
        QTest.qWait(100)
        verify()

    def test_quick_open_lists_each_path_once_and_activates_its_tab(self):
        """快速打开：同一路径只列一次（右侧标签成为别名），选中后切到该标签；最近关闭的标签可直接恢复。"""
        w = self.window
        w.closed_tabs_history = [{'path': r'C:\gone', 'title': 'gone', 'is_shell': False}]
        entries = w._quick_open_entries()
        tabs = [entry for entry in entries if entry['group'] == app.tr('打开的标签')]
        self.assertEqual(len(tabs), 1)
        self.assertIn(app.tr('右侧'), tabs[0]['aliases'])
        with patch.object(w, 'set_active_pane_to_group') as activate:
            tabs[0]['run']()
        activate.assert_called_once_with(w.tab_widget)
        closed = next(entry for entry in entries if entry['group'] == app.tr('最近关闭'))
        closed['run']()
        w.add_new_tab.assert_called_with(r'C:\gone', is_shell=False, target_tabwidget=w.get_active_group_tabwidget())
        self.assertEqual(w.closed_tabs_history, [])

    def test_workspace_and_group_prefixes_share_search_roots(self):
        w = self.window
        pane = self.panes[0]
        pane.bookmark_group_color = '#64B5F6'
        pane.tab_group_name = 'Sources'
        pane.tab_group_collapsed = True
        self.config['named_workspaces'] = {'Tooling': {'groups': [
            {'tabs': [{'path': r'C:\src'}, {'path': 'shell:RecycleBinFolder'}]},
            {'tabs': [{'path': r'D:\docs'}]}]}}
        with patch.object(w, '_refresh_tab_labels'):
            picker = CommandPalette(w, quick_open=w._quick_open_entries)
        self.addCleanup(picker.deleteLater)
        with patch.object(w, 'switch_named_workspace') as switch:
            picker.query.setText('@tool')
            picker.choose_current()
            picker.selected_entry['run']()
            switch.assert_called_once_with('Tooling')
        with patch.object(w, 'set_tab_group_collapsed') as expand, patch.object(w, '_activate_pane') as activate:
            picker.query.setText('#src')
            picker.choose_current()
            picker.selected_entry['run']()
            expand.assert_called_once_with(pane, w.tab_widget, False)
            activate.assert_called_once_with(pane)

        dialog = app.SearchDialog(pane.current_path, w)
        self.addCleanup(dialog.close)
        dialog._rebuild_roots_menu()
        menus = {a.text(): a.menu() for a in dialog.roots_menu.actions() if a.menu()}
        menus[app.tr('工作区')].actions()[0].trigger()
        self.assertEqual(dialog.path_input.text().split(' | '), [r'C:\src', r'D:\docs'])
        menus[app.tr('标签组')].actions()[0].trigger()
        self.assertEqual(dialog.path_input.text(), pane.current_path)

    def test_color_theme_picker_previews_then_reverts_or_saves(self):
        """主题选择：上下键即时预览；Esc 恢复原主题且不保存，Enter 保存并保持所选主题。"""
        w = self.window
        native = patch_all('_set_native_app_mode')
        native.start()
        self.addCleanup(native.stop)
        self.addCleanup(app.set_theme, 'light')
        self.config['theme'] = 'light'
        w.apply_theme_config()
        previewed = []

        def step(final_key):
            palette = next(widget for widget in QApplication.topLevelWidgets()
                           if isinstance(widget, CommandPalette) and widget.isVisible())
            QTest.keyClick(palette.query, Qt.Key_Down)
            palette._preview_current()
            previewed.append(app.current_theme_id())
            QTest.keyClick(palette.query, final_key)

        QTimer.singleShot(0, lambda: step(Qt.Key_Escape))
        w.show_color_theme_picker()
        self.assertNotEqual(previewed[-1], 'light')
        self.assertEqual(app.current_theme_id(), 'light')
        self.assertEqual(self.config['theme'], 'light')
        QTimer.singleShot(0, lambda: step(Qt.Key_Return))
        w.show_color_theme_picker()
        self.assertEqual(self.config['theme'], previewed[-1])
        self.assertEqual(app.current_theme_id(), previewed[-1])

    def test_split_controls_fit_languages_and_font_scales(self):
        old_language, old_font = app._app_language, self.qt.font()
        output = Path(tempfile.gettempdir()) / 'tabex-usability-checks'
        output.mkdir(exist_ok=True)
        try:
            for language in ('zh', 'en'):
                for scale in (1, 1.5):
                    app._set_app_language(language)
                    self.window.setFont(QFont('Segoe UI', round(9 * scale)))
                    self.window._activate_split_layout()
                    for width in (800, 1280):
                        self.window.resize(width, 650)
                        self.qt.processEvents()
                        self.window._refresh_context_actions()
                        self.assertLess(self.window.split_controls.height(), 90)
                        for button in (self.window.sync_browse_button, self.window.compare_directories_button):
                            self.assertTrue(self.window.split_controls.rect().contains(button.geometry()))
                            self.assertGreaterEqual(button.width(),
                                                    button.fontMetrics().horizontalAdvance(button.text()) + 6)
                        self.assertEqual(self.window.workspace_tools_button.toolButtonStyle(),
                                         Qt.ToolButtonTextBesideIcon if width >= 900 else Qt.ToolButtonIconOnly)
                    self.assertTrue(self.window.grab().save(str(output / f'split-{language}-{scale}.png')))
        finally:
            app._set_app_language(old_language)
            self.qt.setFont(old_font)

    def test_chrome_hierarchy_in_single_and_split_modes(self):
        """单屏为 Chrome 秩序（标签栏↔地址栏→书签栏→文件区）；分屏为全局书签栏+左右独立（标签栏↔地址栏→文件区）。"""
        w = self.window
        w.resize(1200, 650)
        self.qt.processEvents()

        def top_y(widget):
            return widget.mapTo(w, widget.rect().topLeft()).y()

        def bottom_y(widget):
            return widget.mapTo(w, widget.rect().bottomLeft()).y()

        left_bar = self.panes[0].path_bar
        # 单屏模式：标签栏 → 地址栏（紧贴无间隙） → 书签栏 → 文件内容栈
        self.assertTrue(w._single_pathbar_slot.isVisible())
        self.assertTrue(w._single_bookmark_slot.isVisible())
        self.assertTrue(w._global_bookmark_slot.isHidden())
        self.assertLessEqual(bottom_y(w.tab_widget), top_y(left_bar) + 1)
        self.assertLessEqual(bottom_y(left_bar), top_y(w.menu_bar) + 1)
        self.assertLessEqual(bottom_y(w.menu_bar), top_y(w.content_stack) + 1)

        # 分屏模式：全局书签栏位于双侧面板上方；左右工作台各自保持「标签栏 → 地址栏」
        w._activate_split_layout()
        self.qt.processEvents()
        self.assertTrue(w._global_bookmark_slot.isVisible())
        self.assertTrue(w._single_bookmark_slot.isHidden())
        self.assertTrue(w._single_pathbar_slot.isHidden())
        self.assertLessEqual(bottom_y(w.menu_bar), top_y(w.tab_widget) + 1)
        self.assertLessEqual(bottom_y(w.menu_bar), top_y(w.split_tab_widget) + 1)
        self.assertLessEqual(bottom_y(w.tab_widget), top_y(left_bar) + 1)
        self.assertLessEqual(bottom_y(w.split_tab_widget), top_y(self.panes[1].path_bar) + 1)
        self.assertEqual(w._global_bookmark_slot.height(), w.menu_bar.height())

        # 退出分屏：还原单屏 Chrome 秩序
        w._teardown_split_group()
        self.qt.processEvents()
        self.assertTrue(w._single_pathbar_slot.isVisible())
        self.assertTrue(w._single_bookmark_slot.isVisible())
        self.assertTrue(w._global_bookmark_slot.isHidden())
        self.assertLessEqual(bottom_y(w.tab_widget), top_y(left_bar) + 1)
        self.assertLessEqual(bottom_y(left_bar), top_y(w.menu_bar) + 1)
        self.assertLessEqual(bottom_y(w.menu_bar), top_y(w.content_stack) + 1)
