"""TabEx 回归测试：标签会话、分组、地址栏路径解析及位置不可用提示条。

阅读方法：每个 test_ 开头的方法就是一个测试用例，下面的中文说明描述场景和预期。
assertEqual / assertTrue / assertFalse：检查实际结果是否等于预期、是否为真或为假。
assertRaises：检查危险或无效操作是否按预期报错；这里报错反而表示保护生效。
patch / SimpleNamespace：用可控的模拟对象代替外部服务或界面对象，不代表真实环境测试。
TemporaryDirectory：在临时目录中准备文件，退出后自动清理，不使用用户的工作文件。
setUp：每个用例执行前准备环境；setUpClass：同一组用例共用的环境只准备一次。

运行：python -m unittest discover -s tests -p "test_regressions_tabs.py" -v
覆盖边界：包含真实临时文件和 Qt 窗口测试，但不覆盖真实网络盘、Everything 服务、
系统回收站、完整 Explorer 交互及长时间性能压测；截图生成不等于自动验证视觉正确性。
"""

import ctypes
import os
from pathlib import Path
import tempfile
import time
import types
import unittest
import zipfile
from unittest.mock import Mock, patch
from PyQt5.QtWidgets import QApplication, QVBoxLayout

from regression_support import app, patch_all


class SessionPersistenceTests(unittest.TestCase):
    """标签会话的收集、去重写盘与分屏恢复，共 4 个用例。标签用模拟对象，不创建 Explorer 视图。"""

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.module = app

    @staticmethod
    def tab(path, pinned=False, color=''):
        return types.SimpleNamespace(current_path=path, is_pinned=pinned, bookmark_group_color=color,
                                     tab_group_separator_after=bool(color), tab_group_separator_color=color,
                                     tab_group_separator_name='G' if color else '')

    @staticmethod
    def stack(tabs):
        return types.SimpleNamespace(count=lambda: len(tabs), widget=lambda index: tabs[index])

    def host(self, left, right=(), pinned=(), split_active=False, split_current=0):
        window = self.module.MainWindow
        names = ('_get_pinned_paths_from_config',
                 '_normalize_path_for_compare', 'save_session_snapshot', '_get_last_active_tab_path',
                 '_restore_split_session')
        host = type('SessionHost', (), {name: getattr(window, name) for name in names})()
        host.config = {'pinned_tabs': list(pinned), 'enable_cache_tabs': True}
        host.tab_widget = Mock()
        host.tab_widget.count.return_value = len(left)
        host.tab_widget.currentIndex.return_value = 0
        host.content_stack = self.stack(list(left))
        host._split_active = split_active
        host.split_tab_widget = Mock()
        host.split_tab_widget.count.return_value = len(right)
        host.split_tab_widget.currentIndex.return_value = split_current
        host.split_content_stack = self.stack(list(right))
        host._all_groups = lambda: [(host.tab_widget, host.content_stack)] + (
            [(host.split_tab_widget, host.split_content_stack)] if host._split_active else [])
        host.get_current_tab_widget = lambda: left[0] if left else None
        host.save_config = Mock()
        return host

    def test_cached_tabs_skip_pinned_and_keep_group_fields(self):
        """旧版缓存投影仅按固定标记排除，同路径的普通标签必须保留。"""
        tabs = [self.tab('C:\\Pinned', pinned=True), self.tab('C:\\Work', color='#E57373'), self.tab('c:\\pinned\\'),
                self.tab('C:\\Work', color='#E57373'), self.tab(''), self.tab('shell:RecycleBinFolder')]
        host = self.host(tabs, pinned=[{'path': 'C:\\PINNED'}])
        host.save_session_snapshot()
        cached = host.config['cached_tabs']
        self.assertEqual([item['path'] for item in cached], ['C:\\Work', 'c:\\pinned\\', 'C:\\Work', 'shell:RecycleBinFolder'])
        self.assertEqual(cached[0], {
            'path': 'C:\\Work', 'is_shell': False, 'bookmark_group_color': '#E57373',
            'tab_group_separator_after': True, 'tab_group_separator_color': '#E57373', 'tab_group_separator_name': 'G',
            'tab_group_name': '', 'tab_group_collapsed': False})
        self.assertTrue(cached[-1]['is_shell'])

    def test_split_session_only_when_active_and_index_clamped(self):
        """右侧分屏仅在开启时记录非固定标签，当前索引越界时收敛到有效范围。"""
        right = [self.tab('C:\\R1'), self.tab('C:\\R2', pinned=True)]
        host = self.host([self.tab('C:\\L')], right, split_active=True, split_current=5)
        host.save_session_snapshot()
        state = host.config['split_session']
        self.assertTrue(state['active'])
        self.assertEqual([item['path'] for item in state['tabs']], ['C:\\R1'])
        self.assertEqual(state['active_index'], 0)
        host._split_active = False
        host.save_session_snapshot()
        self.assertEqual(host.config['split_session'], {'active': False, 'tabs': [], 'active_index': 0})

    def test_snapshot_skips_unchanged_writes_except_immediate(self):
        """会话内容未变化时不重复写盘；关闭/启动时的立即保存始终写入；关闭标签缓存后不记录普通标签。"""
        host = self.host([self.tab('C:\\A')])
        host.save_session_snapshot()
        host.save_config.assert_called_once_with(immediate=False)
        self.assertEqual(host.config['cached_tabs'][0]['path'], 'C:\\A')
        self.assertEqual(host.config['last_active_tab_path'], 'C:\\A')
        host.save_session_snapshot()
        self.assertEqual(host.save_config.call_count, 1)
        host.save_session_snapshot(immediate=True)
        host.save_config.assert_called_with(immediate=True)
        host.config['enable_cache_tabs'] = False
        host.save_session_snapshot()
        self.assertEqual(host.config['cached_tabs'], [])
        self.assertEqual(host.save_config.call_count, 3)

    def test_split_restore_recreates_tabs_or_collapses(self):
        """恢复右侧分屏：逐个在右侧后台创建标签并带回分组色、选中上次标签；全部失败时收起分屏；左侧为空或关闭缓存时不恢复。"""
        host = self.host([self.tab('C:\\L')])
        host.config['split_session'] = {'active': True, 'active_index': 1, 'tabs': [
            {'path': 'C:\\R1', 'is_shell': False, 'tab_group_separator_color': '#81C784'},
            {'path': ''},
            {'path': 'shell:RecycleBinFolder', 'is_shell': True}]}
        for name in ('_activate_split_layout', 'add_new_tab', '_apply_tab_grouping_for_pane', '_teardown_split_group'):
            setattr(host, name, Mock())
        host.split_tab_widget.count.return_value = 2
        self.assertTrue(host._restore_split_session())
        self.assertEqual(host.add_new_tab.call_count, 2)
        first, second = host.add_new_tab.call_args_list
        self.assertEqual(first.args, ('C:\\R1',))
        self.assertIs(first.kwargs['target_tabwidget'], host.split_tab_widget)
        self.assertFalse(first.kwargs['activate'])
        self.assertEqual(first.kwargs['bookmark_group_color'], '#81C784')
        self.assertEqual((second.args, second.kwargs['is_shell']), (('shell:RecycleBinFolder',), True))
        host.split_tab_widget.setCurrentIndex.assert_called_once_with(1)
        host._teardown_split_group.assert_not_called()
        host.add_new_tab.side_effect = RuntimeError('boom')
        self.assertFalse(host._restore_split_session())
        host._teardown_split_group.assert_called_once()
        host.add_new_tab.reset_mock(side_effect=True)
        host.tab_widget.count.return_value = 0
        self.assertFalse(host._restore_split_session())
        host.tab_widget.count.return_value = 1
        host.config['enable_cache_tabs'] = False
        self.assertFalse(host._restore_split_session())
        host.add_new_tab.assert_not_called()


class TabGroupTests(unittest.TestCase):
    """F4 分组、跨组拖动、关闭与恢复标签，共 4 个用例。使用真实 Qt 标签栏和内容栈，标签内容用轻量控件代替 Explorer。"""

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.module = app

    def make_tab(self, path, pinned=False, color=''):
        from PyQt5.QtWidgets import QWidget
        tab = QWidget()
        tab.current_path = path
        tab.is_pinned = pinned
        tab.bookmark_group_color = color
        tab.tab_group_separator_after = False
        tab.tab_group_separator_color = ''
        tab.tab_group_separator_name = ''
        tab.update_tab_title = Mock()
        tab.set_refresh_active = Mock()
        tab.cleanup = Mock()
        return tab

    def host(self, left, right=()):
        from PyQt5.QtWidgets import QStackedWidget, QTabWidget, QWidget
        window = self.module.MainWindow
        names = ('_resolve_group', '_content_stack_for', 'get_active_group_tabwidget', 'insert_tab_group_marker',
                 '_pick_next_tab_group_color', '_group_palette', '_move_ungrouped_tabs_before_existing_ungrouped',
                 'move_tab_across_groups', '_apply_right_neighbor_grouping_for_moved_tabs', 'close_tab',
                 'reopen_closed_tab')
        host = type('TabHost', (), {name: getattr(window, name) for name in names})()
        for name in ('_apply_tab_grouping_for_pane', 'save_pinned_tabs', '_schedule_session_snapshot',
                     'update_navigation_buttons', '_teardown_split_group', 'populate_bookmark_bar_menu',
                     'add_new_tab', 'close', 'show_file_tasks'):
            setattr(host, name, Mock())
        host._get_split_pane = lambda: None
        host.closed_tabs_history = []
        host.max_closed_tabs_history = self.module.MAX_CLOSED_TABS_HISTORY
        for prefix, tabs in (('', left), ('split_', right)):
            tab_widget, stack = QTabWidget(), QStackedWidget()
            for tab in tabs:
                tab_widget.addTab(QWidget(), tab.current_path)
                stack.addWidget(tab)
            setattr(host, prefix + 'tab_widget', tab_widget)
            setattr(host, prefix + 'content_stack', stack)
        return host

    @staticmethod
    def paths(stack):
        return [stack.widget(index).current_path for index in range(stack.count())]

    def test_f4_groups_left_run_and_ungroups_current_only(self):
        """F4 为当前及左侧连续未分组标签建组（遇到已分组或固定标签停止，颜色不与已有分组重复）；
        再按 F4 只取消当前标签并移到未分组区域；当前为固定标签时不分组。"""
        tabs = [self.make_tab('P', pinned=True), self.make_tab('A'), self.make_tab('B', color='#E57373'),
                self.make_tab('C'), self.make_tab('D')]
        host = self.host(tabs)
        with patch_all('show_toast'):
            host.tab_widget.setCurrentIndex(4)
            self.assertTrue(host.insert_tab_group_marker())
            color = tabs[4].bookmark_group_color
            self.assertNotIn(color, ('', '#E57373'))
            self.assertEqual([tab.bookmark_group_color for tab in tabs], ['', '', '#E57373', color, color])
            host.tab_widget.setCurrentIndex(3)
            self.assertTrue(host.insert_tab_group_marker())
            self.assertEqual(self.paths(host.content_stack), ['P', 'C', 'A', 'B', 'D'])
            self.assertEqual(host.tab_widget.currentIndex(), 1)
            self.assertEqual((tabs[3].bookmark_group_color, tabs[4].bookmark_group_color), ('', color))
            host.tab_widget.setCurrentIndex(0)
            self.assertFalse(host.insert_tab_group_marker())
        self.assertEqual(tabs[0].bookmark_group_color, '')
        self.assertEqual(host.save_pinned_tabs.call_count, 2)
        self.assertEqual(host._schedule_session_snapshot.call_count, 2)

    def test_cross_group_move_keeps_pinned_first_and_collapses_empty_split(self):
        """跨组拖动：落点不能插到固定标签之前，按右邻标签调整分组色；右侧拖空后收起分屏；左侧最后一个标签不能拖走。"""
        left = [self.make_tab('P', pinned=True), self.make_tab('A')]
        right = [self.make_tab('R1', color='#81C784'), self.make_tab('R2', color='#81C784')]
        host = self.host(left, right)
        self.assertTrue(host.move_tab_across_groups(host.split_tab_widget, right[0], host.tab_widget, 0))
        self.assertEqual(self.paths(host.content_stack), ['P', 'R1', 'A'])
        self.assertEqual(host.tab_widget.count(), 3)
        self.assertEqual(right[0].bookmark_group_color, '')
        right[0].set_refresh_active.assert_called_with(True)
        host._teardown_split_group.assert_not_called()
        self.assertTrue(host.move_tab_across_groups(host.split_tab_widget, right[1], host.tab_widget, None))
        self.assertEqual(self.paths(host.content_stack), ['P', 'R1', 'A', 'R2'])
        host._teardown_split_group.assert_called_once()
        single = self.host([self.make_tab('only')], [self.make_tab('R')])
        with patch_all('show_toast') as toast:
            self.assertFalse(single.move_tab_across_groups(
                single.tab_widget, single.content_stack.widget(0), single.split_tab_widget, 0))
        toast.assert_called_once()
        self.assertEqual(self.paths(single.content_stack), ['only'])

    def test_close_history_is_capped_and_reopen_restores_latest(self):
        """关闭标签前释放资源并记录路径、标题和 Shell 类型；历史超过上限丢弃最旧记录；恢复时打开最近关闭的标签。"""
        tabs = [self.make_tab(f'C:\\t{index}') for index in range(4)] + [self.make_tab('shell:RecycleBinFolder')]
        host = self.host(tabs)
        host.max_closed_tabs_history = 3
        host.close_tab(4)
        self.assertEqual(host.closed_tabs_history[0],
                         {'path': 'shell:RecycleBinFolder', 'title': 'shell:RecycleBinFolder', 'is_shell': True})
        tabs[4].cleanup.assert_called_once_with()
        tabs[4].set_refresh_active.assert_called_once_with(False)
        for _ in range(3):
            host.close_tab(0)
        self.assertEqual([item['path'] for item in host.closed_tabs_history], ['C:\\t2', 'C:\\t1', 'C:\\t0'])
        self.assertEqual((host.tab_widget.count(), host.content_stack.count()), (1, 1))
        host.close.assert_not_called()
        host.reopen_closed_tab()
        host.add_new_tab.assert_called_once_with('C:\\t2', is_shell=False, target_tabwidget=host.tab_widget)
        self.assertEqual(len(host.closed_tabs_history), 2)

    def test_closing_pinned_or_last_tab(self):
        """关闭固定标签会取消固定并保存；左侧最后一个标签关闭即退出，但有文件任务运行时先显示任务面板。"""
        pinned, other = self.make_tab('C:\\P', pinned=True), self.make_tab('C:\\O')
        host = self.host([pinned, other])
        host.close_tab(0)
        self.assertFalse(pinned.is_pinned)
        host.save_pinned_tabs.assert_called_once_with()
        host._file_task_service = types.SimpleNamespace(has_running_tasks=lambda: True)
        host.close_tab(0)
        host.show_file_tasks.assert_called_once_with()
        host.close.assert_not_called()
        host._file_task_service = None
        host.close_tab(0)
        host.close.assert_called_once_with()
        self.assertEqual(host.closed_tabs_history[0]['path'], 'C:\\O')

    def test_reordering_inside_group_keeps_pinned_tabs_first(self):
        """组内拖动：普通标签拖进固定区（含最后一个固定位）被移到固定区之后；固定标签拖出固定区被移回；标签与内容保持同步。"""
        from PyQt5.QtWidgets import QStackedWidget, QTabWidget, QWidget
        from tabexplorer.tabbar import CustomTabBar
        host = self.host([])
        tab_widget, stack, bar = QTabWidget(), QStackedWidget(), CustomTabBar()
        tab_widget.setTabBar(bar)
        bar.main_window, bar.owner_tabwidget = host, tab_widget
        host.tab_widget, host.content_stack = tab_widget, stack
        for tab in (self.make_tab('P1', pinned=True), self.make_tab('P2', pinned=True),
                    self.make_tab('A'), self.make_tab('B')):
            stack.addWidget(tab)
            tab_widget.addTab(QWidget(), tab.current_path)
        titles = lambda: [tab_widget.tabText(index) for index in range(tab_widget.count())]
        bar.moveTab(3, 1)
        self.assertEqual(self.paths(stack), ['P1', 'P2', 'B', 'A'])
        self.assertEqual(titles(), self.paths(stack))
        bar.moveTab(0, 3)
        self.assertEqual(self.paths(stack), ['P2', 'P1', 'B', 'A'])
        self.assertEqual(titles(), self.paths(stack))
        bar._drag_end_timer.stop()

    def make_drop_host(self, tabs, right=False):
        from PyQt5.QtWidgets import QStackedWidget, QWidget
        from tabexplorer.tabbar import CustomTabBar, DragDropTabWidget

        host = self.host([])
        widget, stack, bar = DragDropTabWidget(), QStackedWidget(), CustomTabBar()
        widget.setTabBar(bar)
        bar.setExpanding(False)
        if right:
            host.split_tab_widget, host.split_content_stack = widget, stack
        else:
            host.tab_widget, host.content_stack = widget, stack
        bar.main_window, bar.owner_tabwidget = host, widget
        widget.main_window = host
        host.config = {}
        host._on_group_tab_changed = Mock()
        host._apply_tab_grouping_for_pane = lambda tw: tw.tabBar().refresh_group_decorations()

        for tab in tabs:
            stack.addWidget(tab)
            widget.addTab(QWidget(), tab.current_path)

        def add(path, target_tabwidget, **kwargs):
            self.assertIs(target_tabwidget, widget)
            tab = self.make_tab(path, color=kwargs.get('bookmark_group_color', ''))
            tab.tab_group_name = kwargs.get('tab_group_name', '')
            tab.tab_group_collapsed = kwargs.get('tab_group_collapsed', False)
            stack.addWidget(tab)
            index = widget.addTab(QWidget(), path)
            widget.setCurrentIndex(index)
            host._apply_tab_grouping_for_pane(widget)
            return index

        host.add_new_tab = Mock(side_effect=add)
        widget.resize(700, 100)
        widget.show()
        self.app.processEvents()
        host._apply_tab_grouping_for_pane(widget)
        self.app.processEvents()
        self.addCleanup(widget.close)
        self.addCleanup(bar._drag_end_timer.stop)
        return host, widget, stack, bar

    def drop_paths(self, widget, bar, index, paths):
        from PyQt5.QtCore import QMimeData, QPoint, QPointF, Qt, QUrl
        from PyQt5.QtGui import QDropEvent

        mime = QMimeData()
        mime.setUrls([QUrl.fromLocalFile(str(path)) for path in paths])
        pos = (bar.mapTo(widget, bar.tabRect(index).center()) if index is not None
               else QPoint(widget.width() - 2, bar.mapTo(widget, bar.rect().center()).y()))
        event = QDropEvent(QPointF(pos), Qt.CopyAction, mime, Qt.LeftButton, Qt.NoModifier)
        widget.dropEvent(event)
        self.assertTrue(event.isAccepted())

    def test_drop_paths_into_group_keeps_order_and_group_metadata(self):
        tabs = [self.make_tab('Pinned', pinned=True), self.make_tab('A', color='#E57373'),
                self.make_tab('B', color='#E57373'), self.make_tab('Other', color='#81C784')]
        for tab in tabs[1:3]:
            tab.tab_group_name = 'Work'
            tab.tab_group_collapsed = False
        tabs[3].tab_group_name = 'Other'
        tabs[3].tab_group_collapsed = False
        for right in (False, True):
            with self.subTest(right=right), tempfile.TemporaryDirectory() as temporary:
                # Each widget needs its own content panes.
                panes = [self.make_tab(tab.current_path, tab.is_pinned, tab.bookmark_group_color) for tab in tabs]
                for pane, source in zip(panes, tabs):
                    pane.tab_group_name = getattr(source, 'tab_group_name', '')
                    pane.tab_group_collapsed = False
                host, widget, stack, bar = self.make_drop_host(panes, right)
                folder = Path(temporary) / 'folder'
                folder.mkdir()
                file = Path(temporary) / 'file.txt'
                file.write_text('test', encoding='utf-8')
                self.drop_paths(widget, bar, 1, [folder, file])
                self.assertEqual([os.path.normpath(path) for path in self.paths(stack)],
                                 ['Pinned', 'A', str(folder), str(file.parent), 'B', 'Other'])
                self.assertEqual([stack.widget(i).bookmark_group_color for i in (1, 2, 3, 4)],
                                 ['#E57373'] * 4)
                self.assertEqual([stack.widget(i).tab_group_name for i in (1, 2, 3, 4)], ['Work'] * 4)
                self.assertEqual(stack.widget(5).bookmark_group_color, '#81C784')
                self.assertTrue(host._schedule_session_snapshot.called)

    def test_drop_on_blank_pinned_or_ungrouped_tab_stays_ungrouped(self):
        for index in (0, 3, None):
            with self.subTest(index=index), tempfile.TemporaryDirectory() as temporary:
                tabs = [self.make_tab('Pinned', pinned=True), self.make_tab('A', color='#E57373'),
                        self.make_tab('B', color='#E57373'), self.make_tab('Ungrouped')]
                for tab in tabs[1:3]:
                    tab.tab_group_name, tab.tab_group_collapsed = 'Work', False
                _host, widget, stack, bar = self.make_drop_host(tabs)
                self.drop_paths(widget, bar, index, [Path(temporary)])
                self.assertEqual(stack.widget(stack.count() - 1).bookmark_group_color, '')
                self.assertEqual(self.paths(stack)[:4], ['Pinned', 'A', 'B', 'Ungrouped'])

    def test_drop_into_collapsed_group_expands_it(self):
        tabs = [self.make_tab('A', color='#E57373'), self.make_tab('B', color='#E57373'),
                self.make_tab('Other')]
        for tab in tabs[:2]:
            tab.tab_group_name, tab.tab_group_collapsed = 'Work', True
        _host, widget, stack, bar = self.make_drop_host(tabs)
        with tempfile.TemporaryDirectory() as temporary:
            self.drop_paths(widget, bar, 0, [Path(temporary)])
            self.assertEqual([os.path.normpath(path) for path in self.paths(stack)], ['A', temporary, 'B', 'Other'])
            self.assertEqual(stack.widget(1).bookmark_group_color, '#E57373')
            self.assertFalse(stack.widget(0).tab_group_collapsed)
            self.assertTrue(bar.isTabVisible(2))

    def test_drag_events_on_group_chip_reach_grouped_drop_handler(self):
        from PyQt5.QtCore import QMimeData, QPointF, Qt, QUrl
        from PyQt5.QtGui import QDragEnterEvent, QDragMoveEvent, QDropEvent
        from PyQt5.QtWidgets import QTabBar

        tabs = [self.make_tab('A', color='#E57373'), self.make_tab('Other')]
        tabs[0].tab_group_name, tabs[0].tab_group_collapsed = 'Work', False
        _host, _widget, stack, bar = self.make_drop_host(tabs)
        chip = bar.tabButton(0, QTabBar.LeftSide)
        self.assertIsNotNone(chip)
        with tempfile.TemporaryDirectory() as temporary:
            mime = QMimeData()
            mime.setUrls([QUrl.fromLocalFile(temporary)])
            pos = chip.rect().center()
            for event in (QDragEnterEvent(pos, Qt.CopyAction, mime, Qt.LeftButton, Qt.NoModifier),
                          QDragMoveEvent(pos, Qt.CopyAction, mime, Qt.LeftButton, Qt.NoModifier),
                          QDropEvent(QPointF(pos), Qt.CopyAction, mime, Qt.LeftButton, Qt.NoModifier)):
                self.app.sendEvent(chip, event)
                self.assertTrue(event.isAccepted())
            self.assertEqual([os.path.normpath(path) for path in self.paths(stack)], ['A', temporary, 'Other'])
            self.assertEqual(stack.widget(1).bookmark_group_color, '#E57373')

    def test_grouped_drop_uses_real_add_new_tab(self):
        from tabexplorer import mainwindow

        tabs = [self.make_tab('A', color='#E57373'), self.make_tab('Other', color='#81C784')]
        tabs[0].tab_group_name, tabs[0].tab_group_collapsed = 'Work', False
        tabs[1].tab_group_name, tabs[1].tab_group_collapsed = 'Other', False
        host, widget, stack, bar = self.make_drop_host(tabs)
        host._apply_tab_group_color = Mock()
        host.add_new_tab = lambda *args, **kwargs: mainwindow.MainWindow.add_new_tab(host, *args, **kwargs)
        with tempfile.TemporaryDirectory() as temporary, patch.object(
                mainwindow, 'FileExplorerTab', side_effect=lambda _host, path, **_kwargs: self.make_tab(path)):
            self.drop_paths(widget, bar, 0, [Path(temporary)])
            self.assertEqual([os.path.normpath(path) for path in self.paths(stack)], ['A', temporary, 'Other'])
            self.assertEqual((stack.widget(1).bookmark_group_color, stack.widget(1).tab_group_name),
                             ('#E57373', 'Work'))
            self.assertEqual(stack.widget(2).tab_group_name, 'Other')


class PathParsingTests(unittest.TestCase):
    """地址栏、面包屑、Explorer 位置、慢盘判断和快捷键门控，共 9 个用例。不访问真实网络路径。"""

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.module = app

    def test_file_urls_convert_to_local_and_unc_paths(self):
        """file: 链接支持本地盘、UNC 各种斜杠写法和百分号编码；嵌入视图刷新 UNC 标签时使用的地址也能还原。"""
        convert = self.module._file_url_to_path
        cases = {
            'file:///C:/Program%20Files/App': 'C:\\Program Files\\App',
            'file://server/share/dir': '\\\\server\\share\\dir',
            'file://///server/share': '\\\\server\\share',
            'file:\\\\server\\share\\a b': '\\\\server\\share\\a b',
            'FILE:///D:/': 'D:\\',
            'file:': '',
        }
        for url, expected in cases.items():
            with self.subTest(url=url):
                self.assertEqual(convert(url), expected)
        to_path = self.module.IExplorerBrowserWidget._url_to_path
        self.assertEqual(to_path('file://///server/share/x'), '\\\\server\\share\\x')
        self.assertEqual(to_path('shell:RecycleBinFolder'), 'shell:RecycleBinFolder')
        self.assertEqual(to_path(None), '')

    def test_breadcrumb_segments_and_damaged_unc_repair(self):
        """面包屑正确拆分本地盘、UNC 共享根和 Shell 路径；历史会话中丢失一个反斜杠的 UNC 路径自动修复。"""
        split = lambda path: self.module.SimplePathBar._split_path(None, path)
        self.assertEqual(split('C:/Work/Repo/'), [('C:', 'C:\\'), ('Work', 'C:\\Work'), ('Repo', 'C:\\Work\\Repo')])
        self.assertEqual(split('\\\\server\\share\\team'),
                         [('\\\\server\\share', '\\\\server\\share\\'), ('team', '\\\\server\\share\\team')])
        self.assertEqual(split('shell:Desktop'), [('shell:Desktop', 'shell:Desktop')])
        self.assertEqual(split(''), [])
        normalize = lambda path: self.module.FileExplorerTab._normalize_local_path(None, path)
        cases = {'\\server\\share\\team': '\\\\server\\share\\team', '/server/share': '\\\\server\\share',
                 '\\\\server\\share': '\\\\server\\share', 'C:/Work/../Repo': 'C:\\Repo', '\\single': '\\single'}
        for path, expected in cases.items():
            with self.subTest(path=path):
                self.assertEqual(normalize(path), expected)
        for path in ('shell:Desktop', '::{20D04FE0-3AEA-1069-A2D8-08002B30309D}', None):
            self.assertEqual(normalize(path), path)

    def test_common_folder_names_translate_between_languages(self):
        """中英文常用目录名互转只返回实际存在的路径；已存在或找不到对应目录时原样返回。"""
        translate = self.module.translate_common_path
        with tempfile.TemporaryDirectory() as directory:
            Path(directory, 'Documents', 'Work').mkdir(parents=True)
            self.assertEqual(translate(os.path.join(directory, '文档', 'Work')),
                             os.path.join(directory, 'Documents', 'Work'))
            missing = os.path.join(directory, '下载', 'x')
            self.assertEqual(translate(missing), missing)
            self.assertEqual(translate(directory), directory)
        self.assertEqual(translate(''), '')

    def test_slow_path_detection_is_consistent(self):
        """UNC、OneDrive 和映射网络盘判定为慢盘，本地固定盘不是；模块函数与标签方法结论一致。"""
        import ctypes
        checks = (self.module._path_is_slow_for_shell, lambda path: self.module.FileExplorerTab._is_slow_path(None, path))
        cases = {'\\\\server\\share': True, '//server/share': True, 'C:\\Users\\me\\OneDrive - Corp\\doc': True,
                 '': False, os.environ.get('SystemRoot', 'C:\\Windows'): False}
        for path, expected in cases.items():
            for check in checks:
                with self.subTest(path=path, check=check):
                    self.assertIs(check(path), expected)
        with patch.object(ctypes.windll.kernel32, 'GetDriveTypeW', return_value=4) as drive_type:
            for check in checks:
                self.assertTrue(check('Z:\\team'))
        drive_type.assert_called_with('Z:\\')

    def path_bar_host(self, current):
        tab = self.module.FileExplorerTab
        host = types.SimpleNamespace(current_path=current, navigate_to=Mock(), path_bar=Mock(), main_window=None)
        host._is_slow_path = types.MethodType(tab._is_slow_path, host)
        return host, types.MethodType(tab.on_path_bar_changed, host)

    def test_zip_folder_navigation_and_parent(self):
        from tabexplorer.navigation import NavigationMixin
        with tempfile.TemporaryDirectory() as directory:
            archive = os.path.join(directory, 'files.zip')
            with zipfile.ZipFile(archive, 'w') as stream:
                stream.writestr('folder/nested/file.txt', 'data')
            folder = os.path.join(archive, 'folder')
            nested = os.path.join(folder, 'nested')
            host, change = self.path_bar_host(directory)
            change(folder)
            host.navigate_to.assert_called_once_with(folder)

            tab = types.SimpleNamespace(
                current_path=nested, navigate_to=Mock())
            self.module.FileExplorerTab.go_up(tab, force=True)
            tab.navigate_to.assert_called_once_with(folder, skip_async_check=True)

            nav = types.SimpleNamespace(
                _normalize_local_path=lambda path: path,
                _is_control_panel_path=lambda path: False,
                _is_slow_path=lambda path: False,
                _perform_navigation=Mock(), _hide_loading_indicator=Mock(),
                _show_network_error=Mock())
            NavigationMixin.navigate_to(nav, folder, skip_async_check=True)
            nav._perform_navigation.assert_called_once_with(folder, True)
            nav._show_network_error.assert_not_called()

    @unittest.skipUnless(os.name == 'nt', 'Windows Shell required')
    def test_zip_folder_shell_completion_resolves_parsing_name(self):
        from tabexplorer import shellview
        if not shellview._COMTYPES_AVAILABLE:
            self.skipTest('comtypes required')
        with tempfile.TemporaryDirectory() as directory:
            archive = os.path.join(directory, 'files.zip')
            with zipfile.ZipFile(archive, 'w') as stream:
                stream.writestr('100%20/nested/file.txt', 'data')
            folder = os.path.join(archive, '100%20', 'nested')
            shell = ctypes.windll.shell32
            parse = shell.SHParseDisplayName
            parse.argtypes = [ctypes.c_wchar_p, ctypes.c_void_p,
                              ctypes.POINTER(ctypes.c_void_p), ctypes.c_ulong, ctypes.c_void_p]
            parse.restype = ctypes.c_long
            pidl = ctypes.c_void_p()
            self.assertEqual(parse(folder, None, ctypes.byref(pidl), 0, None), 0)
            completed = Mock()
            try:
                get_path = shell.SHGetPathFromIDListW
                get_path.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p]
                get_path.restype = ctypes.c_int
                self.assertFalse(get_path(pidl, ctypes.create_unicode_buffer(32768)))
                shellview._NavEventSink(completed).OnNavigationComplete(pidl)
                completed.assert_called_once_with(folder)
            finally:
                ctypes.windll.ole32.CoTaskMemFree(pidl)
            widget = shellview.IExplorerBrowserWidget()
            try:
                with patch.object(widget._git_overlay, 'schedule'):
                    widget._on_nav_complete(folder)
                self.assertEqual(widget._url_to_path(widget.property('LocationURL')), folder)
            finally:
                widget.deleteLater()

    def test_path_bar_navigation_does_not_probe_network_paths(self):
        """地址栏：file: 链接转为本地/UNC 路径；UNC 不做存在性探测直接交给导航；与当前路径相同不重复导航；
        不存在的本地路径提示并恢复地址栏。"""
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory, 'Work Dir')
            target.mkdir()
            host, change = self.path_bar_host(directory)
            with patch_all('show_toast') as toast, \
                    patch('os.path.exists', wraps=os.path.exists) as exists:
                change(target.as_uri())
                host.navigate_to.assert_called_once_with(str(target))
                for raw in ('file://server/share/team', '\\\\server\\share\\team'):
                    host.navigate_to.reset_mock()
                    change(raw)
                    host.navigate_to.assert_called_once_with('\\\\server\\share\\team')
                self.assertFalse([call for call in exists.call_args_list if str(call.args[0]).startswith('\\\\')])
                host.navigate_to.reset_mock()
                change(directory.upper() + '\\')
                host.navigate_to.assert_not_called()
                toast.assert_not_called()
                change(os.path.join(directory, 'missing'))
                host.navigate_to.assert_not_called()
                self.assertEqual(toast.call_args.kwargs['level'], 'warning')
                host.path_bar.set_path.assert_called_with(directory)

    def test_path_bar_special_names_and_commands(self):
        """地址栏：shell: 地址与特殊名称按 Shell 路径打开；shell:OneDrive 解析为真实目录；cmd 在当前目录打开命令行。"""
        with tempfile.TemporaryDirectory() as directory:
            host, change = self.path_bar_host(directory)
            with patch_all('show_toast') as toast, \
                    patch_all('launch_shell_tool') as launch, \
                    patch.dict(os.environ, {'OneDrive': directory}):
                for raw in ('shell:RecycleBinFolder', self.module.tr('回收站')):
                    change(raw)
                    host.navigate_to.assert_called_with('shell:RecycleBinFolder', is_shell=True)
                change('shell:onedrive')
                host.navigate_to.assert_called_with(directory)
                change('cmd')
                launch.assert_called_once_with('cmd', directory)
                host.path_bar.set_path.assert_called_with(directory)
                toast.assert_not_called()

    def test_same_address_can_retry_after_navigation_failure(self):
        with tempfile.TemporaryDirectory() as directory:
            host, change = self.path_bar_host(directory)
            host.net_banner = types.SimpleNamespace(isHidden=lambda: False)
            change(directory)
            host.navigate_to.assert_called_once_with(directory)
            host.navigate_to.reset_mock()
            host.net_banner.isHidden = lambda: True
            change(directory)
            host.navigate_to.assert_not_called()

    def test_explorer_location_parsing(self):
        """Explorer 窗口位置：本地与 UNC 的 file: 地址、此电脑等 CLSID、控制面板及名称回退都能转换；未知位置回到主目录。"""
        convert = self.module._explorer_location_to_path
        home = self.module.QDir.homePath()
        cases = [
            (('file:///C:/Work%20Dir', 'Work Dir'), 'C:\\Work Dir'),
            (('file://server/share/team', 'team'), '\\\\server\\share\\team'),
            (('::{20d04fe0-3aea-1069-a2d8-08002b30309d}', None), 'shell:MyComputerFolder'),
            (('::{F02C1A0D-BE21-4350-88B0-7367FC96EF3C}', None), 'shell:NetworkPlacesFolder'),
            (('::{00000000-0000-0000-0000-000000000000}', None), home),
            (('file:///C:/Windows/System32', 'Control Panel'), 'shell:ControlPanelFolder'),
            (('', 'This PC'), 'shell:MyComputerFolder'),
            (('', 'Recycle Bin'), 'shell:RecycleBinFolder'),
            (('', 'Device Manager'), 'shell:ControlPanelFolder'),
            (('', None), home),
            (('C:\\Plain', None), 'C:\\Plain'),
        ]
        for args, expected in cases:
            with self.subTest(args=args):
                self.assertEqual(convert(*args), expected)
        windows = [types.SimpleNamespace(HWND=7, LocationName='other', LocationURL='file:///C:/Other'),
                   types.SimpleNamespace(HWND=42, LocationName='team', LocationURL='file://server/share/team')]
        with patch('win32com.client.Dispatch', return_value=types.SimpleNamespace(Windows=lambda: windows)):
            self.assertEqual(self.module.MainWindow._get_explorer_path(None, 42), '\\\\server\\share\\team')

    def test_shortcut_gate(self):
        """快捷键仅在本进程前台且无文本输入焦点时放行；其他进程前台、本进程其他顶层窗口、弹窗保护期和未松开的修饰键都会屏蔽。"""
        import ctypes
        from PyQt5.QtWidgets import QLineEdit, QWidget
        host = type('GateHost', (), {'_shortcut_gate': self.module.MainWindow._shortcut_gate})()
        editor, other = QLineEdit(), QWidget()
        with patch.object(QApplication, 'focusWidget', return_value=None), \
                patch.object(QApplication, 'activeWindow', return_value=host), \
                patch_all('_foreground_pid', return_value=os.getpid()):
            self.assertEqual(host._shortcut_gate(False), (False, True))
            with patch_all('_foreground_pid', return_value=0):
                self.assertEqual(host._shortcut_gate(False), (True, False))
            with patch.object(QApplication, 'focusWidget', return_value=editor):
                self.assertEqual(host._shortcut_gate(False), (True, False))
            with patch.object(QApplication, 'activeWindow', return_value=other):
                self.assertEqual(host._shortcut_gate(False), (True, False))
            host._shortcut_modal_guard_until = time.monotonic() + 60
            self.assertEqual(host._shortcut_gate(False), (True, True))
            host._shortcut_modal_guard_until = 0
            host._shortcut_wait_for_modifier_release = True
            with patch.object(ctypes.windll.user32, 'GetAsyncKeyState', return_value=0x8000):
                self.assertEqual(host._shortcut_gate(True), (True, True))
            self.assertTrue(host._shortcut_wait_for_modifier_release)
            with patch.object(ctypes.windll.user32, 'GetAsyncKeyState', return_value=0):
                self.assertEqual(host._shortcut_gate(True), (False, True))
            self.assertFalse(host._shortcut_wait_for_modifier_release)


class NetworkBannerTests(unittest.TestCase):
    """位置不可用提示条：原因说明、失败后导航恢复、重试、重新连接、超时与过期失败，共 7 个用例。"""

    UNC = '\\\\srv\\share\\team'
    BAD_NETPATH = -2147024843  # HRESULT_FROM_WIN32(ERROR_BAD_NETPATH)

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.module = app

    def banner_host(self):
        from PyQt5.QtWidgets import QWidget
        tab = self.module.FileExplorerTab
        host = QWidget()
        self.addCleanup(host.deleteLater)
        layout = QVBoxLayout(host)
        host.net_banner = self.module.NetworkErrorBanner(host)
        host.explorer = QWidget(host)
        host.explorer._has_view = False
        host._explorer_placeholder = QWidget(host)
        host._explorer_placeholder.hide()
        for widget in (host.net_banner, host.explorer, host._explorer_placeholder):
            layout.addWidget(widget)
        host._is_cleaning_up = False
        host._nav_in_progress = True
        host.navigate_to = Mock()
        host._hide_loading_indicator = Mock()
        for name in ('_on_navigation_failed', '_handle_navigation_failure', '_show_network_error',
                     '_set_explorer_placeholder', '_dismiss_network_banner', '_on_navigation_succeeded',
                     '_retry_failed_location', '_reconnect_failed_location', '_on_reconnect_finished',
                     '_async_nav_safety_timeout'):
            setattr(host, name, types.MethodType(getattr(tab, name), host))
        host.net_banner.retryRequested.connect(host._retry_failed_location)
        host.net_banner.reconnectRequested.connect(host._reconnect_failed_location)
        host.resize(800, 400)
        host.show()
        return host

    def settle(self):
        for _attempt in range(3):
            self.app.processEvents()

    def test_failure_reasons_and_network_roots(self):
        """HRESULT 还原为 Win32 错误码；断网、凭据、映射盘未连接、超时给出对应建议；UNC 与映射盘识别为网络位置。"""
        import ctypes
        m = self.module
        self.assertEqual(m.win32_error(self.BAD_NETPATH), 53)
        self.assertEqual(m.win32_error(0x80004005), 0x80004005)
        reason, hint = m.describe_failure(53)
        self.assertTrue(reason)
        self.assertEqual(hint, m.tr('请检查网络或 VPN 连接，以及服务器是否在线。'))
        self.assertEqual(m.describe_failure(1326)[1], m.tr('可点击“重新连接”输入凭据。'))
        self.assertEqual(m.describe_failure(m.ERROR_CONNECTION_UNAVAIL)[1],
                         m.tr('映射的网络驱动器未连接，可点击“重新连接”恢复。'))
        self.assertEqual(m.describe_failure(m.NAV_TIMEOUT)[0], m.tr('连接超时：网络位置长时间无响应。'))
        self.assertEqual(m.describe_failure(0x12345678, network=False),
                         (m.tr('错误代码 {}').format('0x12345678'), ''))
        roots = {self.UNC: '\\\\srv\\share', '//srv/share': '\\\\srv\\share', 'z:\\x': 'Z:', '\\\\srv': '',
                 'shell:Desktop': '', '': ''}
        for path, expected in roots.items():
            with self.subTest(path=path):
                self.assertEqual(m.network_root(path), expected)
        self.assertTrue(m.is_network_path(self.UNC))
        with patch.object(ctypes.windll.kernel32, 'GetDriveTypeW', return_value=4):
            self.assertTrue(m.is_network_path('Z:\\team'))
        with patch.object(ctypes.windll.kernel32, 'GetDriveTypeW', return_value=1), \
                patch_all('remembered_remote_name', side_effect=lambda drive: '\\\\srv\\share' if drive == 'Y:' else ''):
            self.assertTrue(m.is_network_path('Y:\\team'))
            self.assertFalse(m.is_network_path('Q:\\team'))

    def test_failed_navigation_shows_banner_and_retry_recovers(self):
        """解析失败显示提示条（含原因、重新连接按钮）并用空白占位代替未加载的视图；重试进入忙碌状态并重新导航，
        导航成功后提示条和占位都消失。"""
        host = self.banner_host()
        banner = host.net_banner
        host._on_navigation_failed(self.UNC, self.BAD_NETPATH)
        self.assertFalse(banner.isVisible())
        self.settle()
        self.assertTrue(banner.isVisible())
        self.assertIn(self.UNC, banner.title_label.toolTip())
        self.assertIn(self.module.tr('请检查网络或 VPN 连接，以及服务器是否在线。'), banner.detail_label.text())
        self.assertTrue(banner.reconnect_button.isVisible())
        self.assertFalse(host._nav_in_progress)
        self.assertTrue(host.explorer.isHidden())
        self.assertFalse(host._explorer_placeholder.isHidden())
        banner.retry_button.click()
        host.navigate_to.assert_called_once_with(self.UNC)
        self.assertTrue(banner.is_busy())
        host._on_navigation_succeeded()
        self.settle()
        self.assertFalse(banner.isVisible())
        self.assertFalse(host.explorer.isHidden())
        self.assertTrue(host._explorer_placeholder.isHidden())

    def test_superseded_and_local_shell_failures_are_ignored(self):
        """失败通知处理前已有导航成功则忽略；Shell 报告的本地路径导航失败沿用系统行为，不显示提示条。"""
        host = self.banner_host()
        host._on_navigation_failed(self.UNC, 0)
        host._on_navigation_succeeded()
        self.settle()
        self.assertFalse(host.net_banner.isVisible())
        with tempfile.TemporaryDirectory() as directory:
            host._on_navigation_failed(directory, 0)
            self.settle()
        self.assertFalse(host.net_banner.isVisible())
        self.assertTrue(host._explorer_placeholder.isHidden())

    def test_initial_failure_does_not_defer_recovery_as_background_navigation(self):
        """错误占位隐藏 Shell 控件后，导航到有效父目录或 Shell 位置必须恢复控件并实际发出导航。"""
        tab = self.module.FileExplorerTab
        with tempfile.TemporaryDirectory() as directory:
            for path, is_shell, background in ((directory, False, False),
                                               ('shell:MyComputerFolder', True, False),
                                               (directory, False, True)):
                with self.subTest(path=path, background=background):
                    host = self.banner_host()
                    old_explorer = host.explorer
                    host.explorer = self.module.IExplorerBrowserWidget(host)
                    host.layout().replaceWidget(old_explorer, host.explorer)
                    old_explorer.hide()
                    old_explorer.deleteLater()
                    host.explorer.show()
                    host.current_path = str(Path(directory) / 'missing' / 'nested')
                    host.main_window = None
                    host.path_bar = Mock()
                    for name in ('_normalize_local_path', '_mark_expected_navigation',
                                 '_perform_navigation', 'navigate_to'):
                        setattr(host, name, types.MethodType(getattr(tab, name), host))
                    host._is_control_panel_path = lambda _path: False
                    host._is_slow_path = lambda _path: False
                    host._is_mycomputer_shell_target = lambda _path: False
                    for name in ('_resume_path_sync_after_navigation', 'update_explorer_status',
                                 '_update_dir_polling', 'update_tab_title', '_add_to_history'):
                        setattr(host, name, Mock())
                    self.settle()
                    host._on_navigation_failed(host.current_path, -2147024894)
                    self.settle()
                    self.assertTrue(host.explorer.isHidden())
                    self.assertTrue(host.net_banner.isVisible())
                    if background:
                        host.hide()
                    def initialize():
                        host.explorer._init_ok = True
                        return True

                    with patch.object(host.explorer, '_ensure_browser', side_effect=initialize), \
                            patch.object(host.explorer, '_navigate_sync') as navigate, \
                            patch_all('_path_is_slow_for_shell', return_value=False):
                        host.navigate_to(path, is_shell=is_shell, skip_async_check=True)
                        if background:
                            navigate.assert_not_called()
                            self.assertEqual(host.explorer._pending_path, path)
                            host.show()
                            self.settle()
                        host.explorer._pending_nav_timer.stop()
                        host.explorer._initialize_pending_browser()
                        navigate.assert_called_once_with(path)
                        self.assertIsNone(host.explorer._pending_path)
                        self.assertFalse(host.explorer.isHidden())
                        host._on_navigation_succeeded()
                        self.settle()
                        self.assertFalse(host.net_banner.isVisible())

    def test_timeout_and_reconnect_results(self):
        """导航超时提示连接超时；重新连接在后台线程执行并传入主窗口句柄：成功后重新打开，取消时恢复原提示，
        期间已离开该位置则不再跳回。"""
        host = self.banner_host()
        banner = host.net_banner
        host._nav_in_progress_path = self.UNC
        host._async_nav_safety_timeout(self.UNC)
        self.assertTrue(banner.isVisible())
        self.assertIn(self.module.tr('连接超时：网络位置长时间无响应。'), banner.detail_label.text())
        created = []

        class FakeWorker:
            def __init__(self, path, hwnd, parent):
                created.append((path, hwnd, parent))
                self.completed = Mock()
                self.start = Mock()

        with patch_all('ReconnectWorker', FakeWorker), patch_all('_retain_thread_until_finished'):
            banner.reconnect_button.click()
        self.assertEqual(created, [(self.UNC, int(host.winId()), host)])
        self.assertTrue(banner.is_busy())
        host._on_reconnect_finished(self.UNC, 0)
        host.navigate_to.assert_called_once_with(self.UNC)
        host._on_reconnect_finished(self.UNC, self.module.ERROR_CANCELLED)
        self.assertIn(self.module.tr('已取消连接。'), banner.detail_label.text())
        self.assertTrue(banner.retry_button.isEnabled())
        host.navigate_to.reset_mock()
        host._on_reconnect_finished('\\\\other\\share', 0)
        host.navigate_to.assert_not_called()

    def test_resolver_failure_reports_reason_and_stale_results_are_dropped(self):
        """后台解析失败时同时报告结束与原因；过期解析结果不再落地；解析期间不刷新旧视图；同步导航作废在途解析。"""
        widget = self.module.IExplorerBrowserWidget
        host = types.SimpleNamespace(_nav_generation=2, _resolving_generation=2, _browser=None,
                                     navigationFinished=Mock(), navigationFailed=Mock())
        widget._on_pidl_resolved(host, self.UNC, None, self.BAD_NETPATH, 2)
        host.navigationFinished.emit.assert_called_once_with(self.UNC, False)
        host.navigationFailed.emit.assert_called_once_with(self.UNC, self.BAD_NETPATH)
        self.assertIsNone(host._resolving_generation)
        host.navigationFailed.reset_mock()
        widget._on_pidl_resolved(host, '\\\\srv\\old', None, self.BAD_NETPATH, 1)
        host.navigationFailed.emit.assert_not_called()
        refresh = types.SimpleNamespace(_nav_generation=3, _resolving_generation=3, _location_url='file:///C:/x',
                                        _navigate_url=Mock(), _has_view=False,
                                        _refresh_shell_view=Mock(return_value=True))
        widget._do_refresh(refresh)
        refresh._navigate_url.assert_not_called()
        refresh._resolving_generation = None
        widget._do_refresh(refresh)
        refresh._navigate_url.assert_called_once_with('file:///C:/x')
        refresh._refresh_shell_view.assert_not_called()
        # 已有视图时原地 IShellView::Refresh，保留选中/滚动/视图模式，不重新导航
        refresh._navigate_url.reset_mock()
        refresh._has_view = True
        widget._do_refresh(refresh)
        refresh._refresh_shell_view.assert_called_once_with()
        refresh._navigate_url.assert_not_called()
        refresh._refresh_shell_view.return_value = False
        widget._do_refresh(refresh)
        refresh._navigate_url.assert_called_once_with('file:///C:/x')
        sync = types.SimpleNamespace(_nav_generation=5, _browser=Mock(), navigationFailed=Mock())
        with tempfile.TemporaryDirectory() as directory:
            missing = os.path.join(directory, 'missing')
            widget._navigate_sync(sync, missing)
        self.assertEqual(sync._nav_generation, 6)
        path, hr = sync.navigationFailed.emit.call_args.args
        self.assertEqual(path, missing)
        self.assertIn(self.module.win32_error(hr), (2, 3))

    def test_network_bookmarks_open_without_ui_thread_probe(self):
        """网络书签直接打开新标签，由标签内提示条报告结果，不在界面线程探测网络路径是否存在。"""
        real_exists = os.path.exists

        def guarded(path):
            if str(path).startswith('\\\\'):
                raise AssertionError('UI thread probed a network path')
            return real_exists(path)

        host = types.SimpleNamespace(get_active_group_tabwidget=lambda: None, add_new_tab=Mock())
        with patch('os.path.exists', side_effect=guarded):
            self.module.MainWindow.open_bookmark_url(host, 'file://///srv/share/team', group_color='#E57373',
                                                     bookmark_node_id='7')
            self.module.MainWindow.open_bookmark_url(host, '\\\\srv\\share\\docs')
        self.assertEqual([call.args[0] for call in host.add_new_tab.call_args_list],
                         ['\\\\srv\\share\\team', '\\\\srv\\share\\docs'])
        self.assertEqual(host.add_new_tab.call_args_list[0].kwargs['bookmark_group_color'], '#E57373')


if __name__ == '__main__':
    unittest.main()
