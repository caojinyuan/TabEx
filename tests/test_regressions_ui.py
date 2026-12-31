"""TabEx 回归测试：模拟正常使用与真实 Qt 控件交互、布局。

阅读方法：每个 test_ 开头的方法就是一个测试用例，下面的中文说明描述场景和预期。
assertEqual / assertTrue / assertFalse：检查实际结果是否等于预期、是否为真或为假。
assertRaises：检查危险或无效操作是否按预期报错；这里报错反而表示保护生效。
patch / SimpleNamespace：用可控的模拟对象代替外部服务或界面对象，不代表真实环境测试。
TemporaryDirectory：在临时目录中准备文件，退出后自动清理，不使用用户的工作文件。
setUp：每个用例执行前准备环境；setUpClass：同一组用例共用的环境只准备一次。

运行：python -m unittest discover -s tests -p "test_regressions_ui.py" -v
覆盖边界：包含真实临时文件和 Qt 窗口测试，但不覆盖真实网络盘、Everything 服务、
系统回收站、完整 Explorer 交互及长时间性能压测；截图生成不等于自动验证视觉正确性。
"""

from collections import OrderedDict
from contextlib import ExitStack
import hashlib
import os
from pathlib import Path
import shutil
import tempfile
import threading
import time
import types
import unittest
from unittest.mock import Mock, patch
from PyQt5.QtCore import Qt, QTimer
from PyQt5.QtWidgets import QApplication, QDialog, QVBoxLayout, QTreeWidgetItem

from regression_support import ROOT, app, patch_all, load_definitions


class NormalUsageTests(unittest.TestCase):
    """模拟正常使用：真实 Qt 窗口、信号和后台线程，不启动原生 Explorer 主窗口。"""

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.module = app

    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        cache_patch = patch_all('_search_cache', self.module.SearchCache())
        cache_patch.start()
        self.addCleanup(cache_patch.stop)

    def pump_until(self, predicate):
        """处理真实 Qt 事件；5 秒仅为防挂死超时，不作为性能达标阈值。"""
        deadline = time.monotonic() + 5
        while not predicate() and time.monotonic() < deadline:
            self.app.processEvents()
        self.assertTrue(predicate(), '等待 Qt 后台操作完成超时')

    def panel(self):
        """建立任务面板，失败时也先取消并回收线程，再清理临时文件。"""
        panel = self.module.FileTaskPanel(None)

        def cleanup():
            for record in panel.records:
                worker = record['worker']
                if worker is not None:
                    worker.request_cancel()
                    self.assertTrue(worker.wait(5000), '文件任务未退出')
            self.app.processEvents()
            panel.close()
            panel.deleteLater()

        self.addCleanup(cleanup)
        return panel

    def search_dialog(self, directory):
        """关闭 Everything，搜索结束或断言失败后都取消并回收本地搜索线程。"""
        with patch_all('detect_everything', return_value=None):
            dialog = self.module.SearchDialog(str(directory))
        dialog.search_content_cb.setChecked(False)
        dialog.file_type_input.setText('txt')

        def cleanup():
            thread = dialog.search_thread
            dialog.close()
            if thread is not None:
                thread.join(5)
                self.assertFalse(thread.is_alive(), '搜索线程未退出')
            dialog.deleteLater()

        self.addCleanup(cleanup)
        return dialog

    def compare_dialog(self, left, right):
        dialog = self.module.DirectoryCompareDialog(None, str(left), str(right))
        self.addCleanup(dialog.deleteLater)
        self.addCleanup(dialog.close)
        return dialog

    def test_long_menu_scrolls_instead_of_second_column(self):
        """工具菜单项很多、屏幕放不下时上下滚动，不另起第二列。"""
        from PyQt5.QtCore import QPoint
        from PyQt5.QtTest import QTest
        from PyQt5.QtWidgets import QMenu
        from tabexplorer import theme as _theme

        class Menu(QMenu):
            def columns(self):
                return self.columnCount()

        menu = Menu()
        self.addCleanup(menu.deleteLater)
        for index in range(200):
            menu.addAction(f'item {index}')
        _theme.apply_menu_style(menu)
        menu.popup(QPoint(0, 0))
        self.app.processEvents()
        try:
            # Windows Qt menus may cover the taskbar, so use the full screen geometry.
            self.assertLessEqual(menu.height(), menu.screen().geometry().height())
            self.assertEqual(menu.columns(), 1)
            last = menu.actions()[-1]
            self.assertFalse(menu.rect().contains(menu.actionGeometry(last)))
            QTest.keyClick(menu, Qt.Key_End)
            self.app.processEvents()
            self.assertIs(menu.activeAction(), last)
            self.assertTrue(menu.rect().contains(menu.actionGeometry(last)))
        finally:
            menu.close()

    def test_standalone_menu_icons_follow_theme_switch(self):
        """标题栏终端按钮的下拉菜单不挂在菜单栏下；深色切回浅色后，菜单线条图标要变回深色，不能保持白色。"""
        from PyQt5.QtWidgets import QMenu, QStyle
        from tabexplorer import theme as _theme, widgets
        saved_theme = _theme._current.id
        menu = QMenu()
        self.addCleanup(menu.deleteLater)
        action = menu.addAction('PowerShell')

        def darkest_alpha_pixel():
            image = action.icon().pixmap(16, 16).toImage()
            pixels = [image.pixelColor(x, y) for x in range(16) for y in range(16)]
            return max((p for p in pixels if p.alpha() > 200), key=lambda p: p.alpha())

        try:
            _theme.set_theme('dark')
            widgets._set_action_icon(action, 'app-powershell', QStyle.SP_DesktopIcon)
            self.assertGreater(darkest_alpha_pixel().lightness(), 150)
            _theme.set_theme('light')
            self.assertLess(darkest_alpha_pixel().lightness(), 100)
        finally:
            _theme.set_theme(saved_theme)

    def test_feature_switch_controls_search_ai_entries(self):
        from tabexplorer.i18n import tr

        path = self.root / 'sample.txt'
        path.write_text('sample', encoding='utf-8')
        for enabled in (False, True):
            with self.subTest(enabled=enabled), patch('tabexplorer.search.ENABLE_AI_MCP', enabled):
                dialog = self.search_dialog(self.root)
                dialog.result_model.append_results([{'path': str(path), 'name': path.name}])
                dialog.show()
                self.app.processEvents()
                self.assertEqual(dialog.ai_summary_btn.isVisible(), enabled)
                index = dialog.result_model.index(0, 0)
                position = dialog.result_list.visualRect(index).center()
                with patch('tabexplorer.search.exec_menu') as execute:
                    dialog.show_result_context_menu(position)
                actions = [action.text() for action in execute.call_args.args[0].actions()]
                self.assertEqual(tr('🤖 AI分析此文件') in actions, enabled)
                self.assertIn(tr('用记事本打开'), actions)

    def test_copy_search_preview_rename_compare_workflow(self):
        """模拟工作流程：复制目录、搜索、确认编辑、批量改名、重新搜索和比较。

        预期：原目录不变，目标内容正确，重命名后旧名称消失，差异窗口显示两项。
        预览通过真实确定按钮接受；不调用 AI 服务或原生 Explorer。
        """
        from PyQt5.QtWidgets import QDialogButtonBox, QPlainTextEdit
        source = self.root / 'source'
        destination = self.root / 'destination'
        source.mkdir()
        destination.mkdir()
        (source / 'draft.txt').write_bytes(b'original\r\n')
        panel = self.panel()
        panel.start_task('copy', [str(source)], str(destination))
        self.pump_until(lambda: not panel.has_running_tasks())
        self.assertEqual(panel.records[0]['errors'], [])
        copied = destination / 'source'
        search = self.search_dialog(copied)
        search.search_input.setEditText('draft')
        search.search_btn.click()
        self.pump_until(lambda: not search.is_searching)
        self.assertEqual([row['path'] for row in search.result_model.snapshot_rows()],
                         [str(copied / 'draft.txt')])
        comparison = self.compare_dialog(source, copied)
        comparison.start_button.click()
        self.pump_until(lambda: not comparison.running)
        self.assertEqual(comparison.table.topLevelItemCount(), 0)
        preview = {}

        def accept_preview():
            dialog = self.app.activeModalWidget()
            if dialog is not None:
                preview['diff'] = dialog.findChild(QPlainTextEdit).toPlainText()
                buttons = dialog.findChild(QDialogButtonBox)
                preview['cancel_default'] = buttons.button(QDialogButtonBox.Cancel).isDefault()
                buttons.button(QDialogButtonBox.Ok).click()

        QTimer.singleShot(50, accept_preview)
        accepted = self.module._confirm_file_preview(None, 'Preview', 'draft.txt', 'original\r\n', 'edited\r\n')
        self.assertTrue(accepted)
        self.assertIn('+edited', preview['diff'])
        self.assertTrue(preview['cancel_default'])
        self.module._atomic_reviewed_write(str(copied / 'draft.txt'), b'original\r\n', b'edited\r\n')
        plan = self.module.plan_from_rows(
            self.module.build_rename_rows([str(copied / 'draft.txt')], 'draft', 'final'))
        panel.start_task('rename', list(plan), rename_plan=plan)
        self.pump_until(lambda: not panel.has_running_tasks())
        self.assertEqual(panel.records[-1]['errors'], [])
        search.search_input.setEditText('final')
        search.search_btn.click()
        self.pump_until(lambda: not search.is_searching)
        self.assertEqual([row['path'] for row in search.result_model.snapshot_rows()],
                         [str(copied / 'final.txt')])
        comparison.start_button.click()
        self.pump_until(lambda: not comparison.running)
        differences = {comparison.table.topLevelItem(index).text(0)
                       for index in range(comparison.table.topLevelItemCount())}
        self.assertEqual(differences, {'draft.txt', 'final.txt'})
        self.assertEqual((source / 'draft.txt').read_bytes(), b'original\r\n')
        self.assertEqual((copied / 'final.txt').read_bytes(), b'edited\r\n')
        self.assertFalse((copied / 'draft.txt').exists())
        self.assertFalse(panel.timer.isActive())
        panel.clear_completed()
        self.assertEqual(panel.table.topLevelItemCount(), 0)
        self.assertEqual(panel.records, [])

    def test_retry_only_failed_items_after_user_confirmation(self):
        """复制部分失败后先取消重试，再补齐源文件并确认重试，只处理失败项。

        预期：成功文件不生成重复副本，错误详情保留，任务结束后搜索缓存失效。
        确认框返回值模拟，其余任务及文件操作真实执行。
        """
        from PyQt5.QtWidgets import QMessageBox
        source = self.root / 'good.txt'
        missing = self.root / 'missing.txt'
        destination = self.root / 'destination'
        destination.mkdir()
        source.write_bytes(b'good')
        panel = self.panel()
        self.module._search_cache.put('before-copy', ['stale'])
        panel.start_task('copy', [str(source), str(missing)], str(destination))
        self.pump_until(lambda: not panel.has_running_tasks())
        record = panel.records[0]
        self.assertEqual(record['failed'], [str(missing)])
        self.assertTrue(record['errors'])
        self.assertIsNone(self.module._search_cache.get('before-copy'))
        panel.select_record(record)
        with patch.object(QMessageBox, 'question', return_value=QMessageBox.No):
            panel.retry_selected()
        self.assertEqual(len(panel.records), 1)
        missing.write_bytes(b'recovered')
        with patch.object(QMessageBox, 'question', return_value=QMessageBox.Yes):
            panel.retry_selected()
        self.pump_until(lambda: not panel.has_running_tasks())
        self.assertEqual(panel.records[1]['paths'], [str(missing)])
        self.assertEqual(panel.records[1]['errors'], [])
        self.assertEqual({path.name for path in destination.iterdir()}, {'good.txt', 'missing.txt'})
        self.assertEqual((destination / 'missing.txt').read_bytes(), b'recovered')

    def test_two_tasks_keep_ui_responsive_across_panel_reopen(self):
        """两个后台任务运行时 Qt 仍处理心跳事件；关闭再打开面板不终止复制。

        用事件暂停实际文件复制，确定任务仍在运行，避免依赖电脑快慢。
        预期：两个任务各自完成，关闭面板不丢记录，全部结束才停止进度定时器。
        """
        source = self.root / 'source.txt'
        source.write_bytes(b'payload')
        destinations = [self.root / 'first', self.root / 'second']
        for destination in destinations:
            destination.mkdir()
        panel = self.panel()
        release = threading.Event()
        entered = [threading.Event(), threading.Event()]
        original_copy = self.module.FileBatchOpWorker._copy_file_task
        heartbeat = []
        timer = QTimer()
        timer.setInterval(0)
        timer.timeout.connect(lambda: heartbeat.append(True))

        def controlled_copy(worker, source_path, destination_path):
            index = 0 if Path(destination_path).parent == destinations[0] else 1
            entered[index].set()
            if not release.wait(5):
                raise RuntimeError('test gate timeout')
            return original_copy(worker, source_path, destination_path)

        with patch.object(self.module.FileBatchOpWorker, '_copy_file_task', controlled_copy):
            try:
                panel.show()
                for destination in destinations:
                    panel.start_task('copy', [str(source)], str(destination))
                timer.start()
                self.pump_until(lambda: all(event.is_set() for event in entered) and len(heartbeat) >= 3)
                self.assertTrue(panel.has_running_tasks())
                panel.refresh_progress()
                panel.clear_completed()
                self.assertEqual(len(panel.records), 2)
                panel.close()
                panel.show()
                self.assertTrue(panel.has_running_tasks())
            finally:
                timer.stop()
                release.set()
                self.pump_until(lambda: not panel.has_running_tasks())
        self.assertFalse(panel.timer.isActive())
        for destination in destinations:
            self.assertEqual((destination / source.name).read_bytes(), b'payload')
        self.assertTrue(all(record['worker'] is None and not record['errors'] for record in panel.records))

    def test_cancel_selected_task_then_start_another_copy(self):
        """用户取消选中复制任务后，可以立即进行下一次正常复制。

        用事件固定取消时机在文件提交之前；预期取消不留下目标或临时文件。
        """
        source = self.root / 'source.txt'
        source.write_bytes(b'payload')
        destination = self.root / 'destination'
        destination.mkdir()
        panel = self.panel()
        entered, release = threading.Event(), threading.Event()
        original_copy = self.module.FileBatchOpWorker._copy_file_task

        def controlled_copy(worker, source_path, destination_path):
            entered.set()
            if not release.wait(5):
                raise RuntimeError('test gate timeout')
            return original_copy(worker, source_path, destination_path)

        with patch.object(self.module.FileBatchOpWorker, '_copy_file_task', controlled_copy):
            try:
                panel.start_task('copy', [str(source)], str(destination))
                self.pump_until(entered.is_set)
                panel.select_record(panel.records[0])
                panel.cancel_selected()
                self.assertTrue(panel.records[0]['worker']._cancel_requested)
            finally:
                release.set()
                self.pump_until(lambda: not panel.has_running_tasks())
        self.assertEqual(list(destination.iterdir()), [])
        self.assertIn(self.module.tr('已取消'), panel.row_for(panel.records[0]).text(2))
        panel.start_task('copy', [str(source)], str(destination))
        self.pump_until(lambda: not panel.has_running_tasks())
        self.assertEqual((destination / source.name).read_bytes(), b'payload')
        self.assertEqual(panel.records[-1]['errors'], [])

    def test_repeated_search_window_open_search_close(self):
        """重复打开搜索窗口并切换关键字，首次扫描后复用缓存，不残留上次结果。

        五次真实本地搜索窗口，每个窗口先搜 alpha 再搜 beta，均校验结果路径。
        首次关闭后线程结束；后续窗口从缓存加载，不新建搜索线程。
        仅缓存使用固定时钟，避免慢机器上 5 秒 TTL 到期；Qt 和线程仍使用真实时间。
        """
        namespace = load_definitions(
            {'SearchCache'}, OrderedDict=OrderedDict, threading=threading, hashlib=hashlib,
            time=types.SimpleNamespace(monotonic=lambda: 100.0))
        cache_patch = patch_all('_search_cache', namespace['SearchCache']())
        cache_patch.start()
        self.addCleanup(cache_patch.stop)
        for name in ('alpha.txt', 'beta.txt'):
            (self.root / name).write_bytes(b'content')
        for iteration in range(5):
            with self.subTest(iteration=iteration):
                dialog = self.search_dialog(self.root)
                dialog.show()
                for keyword in ('alpha', 'beta'):
                    dialog.search_input.setEditText(keyword)
                    dialog.search_btn.click()
                    self.pump_until(lambda: not dialog.is_searching)
                    self.assertEqual([row['path'] for row in dialog.result_model.snapshot_rows()],
                                     [str(self.root / f'{keyword}.txt')])
                thread = dialog.search_thread
                dialog.close()
                if iteration == 0:
                    self.assertIsNotNone(thread)
                    thread.join(5)
                    self.assertFalse(thread.is_alive())
                else:
                    self.assertIsNone(thread)

    def test_close_search_during_active_work_cancels_producer(self):
        """搜索进行中关闭窗口会通知后台退出，不必等待全部目录扫描完成。

        模拟扫描器等待取消事件，但窗口、任务对象和后台线程均真实运行。
        """
        dialog = self.search_dialog(self.root)
        entered = threading.Event()
        saw_cancel = threading.Event()

        def controlled_search(task, *args):
            entered.set()
            if task.cancel_event.wait(5):
                saw_cancel.set()

        with patch.object(self.module.SearchDialog, 'do_search', controlled_search):
            dialog.search_input.setEditText('test')
            dialog.search_btn.click()
            thread = dialog.search_thread
            try:
                self.pump_until(entered.is_set)
            finally:
                dialog.close()
                thread.join(5)
        self.assertTrue(saw_cancel.is_set())
        self.assertFalse(thread.is_alive())

    def test_compare_invalid_path_then_correct_and_retry(self):
        """比较目录输错路径后显示错误；修正路径重新比较，可正常显示差异。

        预期：失败和成功两次结束后都恢复比较按钮，停止按钮禁用。
        """
        left, right = self.root / 'left', self.root / 'right'
        left.mkdir()
        right.mkdir()
        (left / 'only.txt').write_bytes(b'left')
        dialog = self.compare_dialog(left, self.root / 'missing')
        dialog.start_button.click()
        self.pump_until(lambda: not dialog.running)
        self.assertIn('missing', dialog.status.text())
        self.assertTrue(dialog.start_button.isEnabled())
        self.assertFalse(dialog.stop_button.isEnabled())
        dialog.paths[1].setText(str(right))
        dialog.start_button.click()
        self.pump_until(lambda: not dialog.running)
        self.assertEqual(dialog.table.topLevelItemCount(), 1)
        self.assertEqual(dialog.table.topLevelItem(0).text(0), 'only.txt')
        self.assertTrue(dialog.start_button.isEnabled())
        self.assertFalse(dialog.stop_button.isEnabled())


class InterfaceTests(unittest.TestCase):
    """交互回归：真实 Qt 控件验证可用状态、活动侧和布局，不启动原生 Explorer。"""

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.module = app

    def pump_until(self, predicate):
        deadline = time.monotonic() + 5
        while not predicate() and time.monotonic() < deadline:
            self.app.processEvents()
        self.assertTrue(predicate())

    def pinning_host(self):
        """真实 Qt 标签及内容栈，隔离配置写入与原生 Shell，只保留固定和分组逻辑。"""
        from PyQt5.QtWidgets import QWidget, QTabWidget, QStackedWidget
        module = self.module

        class Host(QWidget):
            pin_tab = module.MainWindow.pin_tab
            unpin_tab = module.MainWindow.unpin_tab
            sort_tabs_by_pinned = module.MainWindow.sort_tabs_by_pinned
            _refresh_tab_labels = module.MainWindow._refresh_tab_labels
            _apply_tab_grouping_for_pane = module.MainWindow._apply_tab_grouping_for_pane
            _apply_tab_group_color = module.MainWindow._apply_tab_group_color

        owner = Host()
        self.addCleanup(owner.deleteLater)
        owner.config = {'show_tab_group_markers': True}
        groups = [(QTabWidget(owner), QStackedWidget(owner)) for _index in range(2)]
        owner.tab_widget, owner.content_stack = groups[0]
        owner.split_tab_widget, owner.split_content_stack = groups[1]
        owner._all_groups = lambda: groups
        owner._resolve_group = lambda target: (groups[1] + (True,) if target is groups[1][0] else groups[0] + (False,))
        owner._content_stack_for = lambda target: groups[1][1] if target is groups[1][0] else groups[0][1]
        owner.save_pinned_tabs = Mock()
        owner._schedule_session_snapshot = Mock()
        for side, (tabs, stack) in enumerate(groups):
            bar = module.CustomTabBar()
            bar.main_window = owner
            bar.owner_tabwidget = tabs
            tabs.setTabBar(bar)
            for name, pinned, color in (('first', True, ''), ('second', True, ''),
                                        ('group-one', False, '#64B5F6'), ('group-two', False, '#64B5F6'),
                                        ('plain', False, '')):
                pane = QWidget()
                pane.current_path = rf'C:\side-{side}\{name}'
                pane.is_pinned = pinned
                pane.bookmark_group_color = color
                pane.update_tab_title = owner._refresh_tab_labels
                stack.addWidget(pane)
                tabs.addTab(QWidget(), name)
            tabs.setCurrentIndex(4)
        owner._refresh_tab_labels()
        return owner, groups

    def test_pinning_preserves_existing_red_pin_after_group_refresh(self):
        """再固定一个标签后，旧固定标签仍显示原红色图钉；重复分组刷新和标题缓存不清除它。"""
        owner, groups = self.pinning_host()
        for tabs, stack in groups:
            with self.subTest(side=groups.index((tabs, stack))):
                original_pins = [stack.widget(0), stack.widget(1)]
                newly_pinned = stack.widget(4)
                owner.pin_tab(4, target_tabwidget=tabs)
                owner._apply_tab_grouping_for_pane(tabs)
                owner._refresh_tab_labels()
                for pane in original_pins + [newly_pinned]:
                    self.assertTrue(pane.is_pinned)
                    icon = tabs.tabIcon(stack.indexOf(pane))
                    self.assertEqual(icon.cacheKey(), self.module._pinned_tab_icon().cacheKey())
                self.assertIs(stack.widget(tabs.currentIndex()), newly_pinned)
                self.assertEqual(newly_pinned.bookmark_group_color, '')

    def test_unpin_moves_plain_tab_to_end_and_preserves_other_order(self):
        """取消固定且无分组的标签移到所属侧最右端，其他固定/分组/普通标签顺序和当前选中不变。"""
        owner, groups = self.pinning_host()
        for tabs, stack in groups:
            with self.subTest(side=groups.index((tabs, stack))):
                before = [stack.widget(index) for index in range(stack.count())]
                pages = [tabs.widget(index) for index in range(tabs.count())]
                tabs.setCurrentIndex(0)
                owner.unpin_tab(0, target_tabwidget=tabs)
                self.assertEqual([stack.widget(index) for index in range(stack.count())], before[1:] + before[:1])
                self.assertEqual([tabs.widget(index) for index in range(tabs.count())], pages[1:] + pages[:1])
                self.assertIs(stack.widget(tabs.currentIndex()), before[0])
                self.assertTrue(tabs.tabIcon(tabs.currentIndex()).isNull())
                self.assertEqual(tabs.tabIcon(0).cacheKey(), self.module._pinned_tab_icon().cacheKey())
                self.assertEqual([pane.bookmark_group_color for pane in before[2:4]], ['#64B5F6', '#64B5F6'])

    @unittest.skipIf(os.environ.get('QT_QPA_PLATFORM') == 'offscreen', 'offscreen 平台不渲染文字/emoji，截图中没有图钉')
    def test_long_pinned_tab_keeps_original_red_marker_visible(self):
        """长名称左侧省略时保留独立红图钉；固定和取消固定不会改变红钉外观。"""
        from PyQt5.QtWidgets import QStyle, QStyleOptionTab
        owner, groups = self.pinning_host()
        tabs, stack = groups[0]
        bar = tabs.tabBar()
        bar.setStyleSheet('QTabBar::tab { width: 120px; height: 28px; padding: 2px 4px; }')
        bar.setElideMode(Qt.ElideLeft)
        stack.widget(0).current_path = r'C:\some-very-long-parent\some-very-long-directory-name'
        owner._refresh_tab_labels()
        owner.resize(900, 100)
        tabs.resize(880, 90)
        tabs.show()
        groups[1][0].hide()
        owner.show()
        tabs.setCurrentIndex(0)
        self.app.processEvents()
        option = QStyleOptionTab()
        bar.initStyleOption(option, 0)
        marker = bar.style().subElementRect(QStyle.SE_TabBarTabText, option, bar)
        self.assertFalse(option.icon.isNull())
        self.assertGreater(marker.left(), bar.tabRect(0).left())
        image = bar.grab(bar.tabRect(0)).toImage()
        red_pixels = sum(image.pixelColor(x_pos, y_pos).alpha() > 0
                         and image.pixelColor(x_pos, y_pos).red() > 150
                         and image.pixelColor(x_pos, y_pos).green() < 120
                         for y_pos in range(image.height()) for x_pos in range(image.width()))
        self.assertGreater(red_pixels, 5)
        self.assertTrue(bar.grab().save(os.path.join(tempfile.gettempdir(), 'TabEx-pin-check.png')))
        owner.close()

    def test_task_partial_failure_success_and_notification_actions(self):
        """部分失败可重试、查看记录，成功任务不能重试；通知动作打开真实目标位置。"""
        from PyQt5.QtWidgets import QMessageBox, QWidget, QToolButton, QToolTip
        from PyQt5.QtGui import QCursor
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / 'one.txt'
            source.write_bytes(b'payload')
            missing = Path(directory) / 'missing.txt'
            destination = Path(directory) / 'destination'
            destination.mkdir()
            owner = QWidget()
            owner.add_new_tab = Mock()
            panel = self.module.FileTaskPanel(owner)
            button = QToolButton(owner)
            owner.file_tasks_button = button
            owner._file_task_panel = panel
            owner.show()
            button.show()
            update_indicator = lambda: self.module.MainWindow._update_task_indicator(owner)
            panel.tasks_changed.connect(update_indicator)
            update_indicator()
            try:
                with patch_all('show_toast') as toast:
                    panel.start_task('copy', [str(source), str(missing)], str(destination))
                    first = panel.records[0]
                    _, progress, details, retry = panel._row_controls[first['id']]
                    self.assertFalse(progress.isHidden())
                    self.assertTrue(details.isHidden())
                    self.assertTrue(retry.isHidden())
                    self.assertIn('运行 1', button.toolTip())
                    self.assertIn('成功 0 项，失败 0 项', button.toolTip())
                    with patch.object(QToolTip, 'isVisible', return_value=True), \
                            patch.object(QToolTip, 'text', side_effect=button.toolTip), \
                            patch.object(QCursor, 'pos', return_value=button.mapToGlobal(button.rect().center())), \
                            patch.object(QToolTip, 'showText') as refresh_tip:
                        self.pump_until(lambda: not panel.has_running_tasks())
                        self.assertEqual(refresh_tip.call_args.args[1], button.toolTip())
                    self.assertIn('成功 1 项，失败 1 项', button.toolTip())
                    status = panel.row_for(first).text(2)
                    self.assertIn('部分失败：成功 1 项，失败 1 项', status)
                    self.assertIn(first['errors'][0].splitlines()[0], status)
                    self.assertTrue(progress.isHidden())
                    self.assertFalse(details.isHidden())
                    self.assertFalse(retry.isHidden())
                    self.assertTrue(panel.retry_button.isEnabled())
                    self.assertTrue(panel.errors_button.isEnabled())
                    self.assertFalse(panel.cancel_button.isEnabled())
                    self.assertEqual(panel.task_counts(), (0, 1))
                    toast.assert_called_once()
                    toast.call_args.kwargs['action']()
                    self.assertTrue(panel.isVisible())
                    self.assertEqual(panel.selected_record()['failed'], [str(missing)])
                    panel.hide()
                    toast.reset_mock()
                    panel.start_task('copy', [str(source)], str(destination))
                    self.pump_until(lambda: not panel.has_running_tasks())
                    self.assertFalse(panel.retry_button.isEnabled())
                    self.assertFalse(panel.errors_button.isEnabled())
                    toast.assert_called_once()
                    self.assertEqual(toast.call_args.kwargs['action_text'], '打开位置')
                    toast.call_args.kwargs['action']()
                    owner.add_new_tab.assert_called_once_with(str(destination))
                    self.assertIs(panel.selected_record(), panel.records[1])
                    with patch.object(QMessageBox, 'question', return_value=QMessageBox.No) as confirm:
                        retry.click()
                    self.assertEqual(confirm.call_args.args[2], str(missing))
                    self.assertEqual(len(panel.records), 2)
                    panel.select_record(first)
                    self.assertTrue(panel.retry_button.isEnabled())
                    self.assertIn('成功 2 项，失败 1 项', button.toolTip())
                    panel.clear_completed()
                    self.assertIn('成功 0 项，失败 0 项', button.toolTip())
            finally:
                for record in panel.records:
                    if record['worker'] is not None:
                        record['worker'].request_cancel()
                        record['worker'].wait(5000)
                self.app.processEvents()
                panel.close()
                owner.deleteLater()

    def test_action_toast_is_nonmodal_clickable_and_pauses_on_hover(self):
        """各级提示使用主题卡片底色与左侧强调色条；不抢激活，动作可点击，悬停暂停且关闭清理。"""
        from PyQt5.QtWidgets import QWidget, QLabel
        from PyQt5.QtGui import QPalette
        from PyQt5.QtCore import QEvent
        owner = QWidget()
        owner.resize(800, 600)
        self.addCleanup(owner.deleteLater)
        info = self.module.qcolor('focus-border').name()
        accents = {'info': info, 'success': '#16a34a', 'warning': '#d97706',
                   'error': '#dc2626', 'critical': '#dc2626', 'unknown': info}
        expected_bg = self.module.qcolor('widget-bg').name()
        expected_fg = self.module.qcolor('widget-fg').name()
        for level, accent in accents.items():
            with self.subTest(level=level):
                action = Mock()
                toast = self.module.show_toast(owner, '文件任务', '成功 3 项，失败 0 项', level=level,
                                               action_text='打开位置', action=action)
                try:
                    self.app.processEvents()
                    self.assertTrue(toast.testAttribute(Qt.WA_ShowWithoutActivating))
                    self.assertFalse(toast.testAttribute(Qt.WA_TransparentForMouseEvents))
                    self.assertLessEqual(toast.width(), 420)
                    self.assertFalse(toast.isModal())
                    pixmap = toast.grab()
                    image = pixmap.toImage()
                    dpr = pixmap.devicePixelRatio()
                    self.assertEqual(image.pixelColor(round(2 * dpr), image.height() // 2).name(), accent)
                    self.assertEqual(image.pixelColor(round(8 * dpr), image.height() // 2).name(), expected_bg)
                    title_label = toast.findChild(QLabel)
                    self.assertEqual(title_label.palette().color(QPalette.WindowText).name(), expected_fg)
                    self.assertEqual(toast.action_button.palette().color(QPalette.ButtonText).name(), expected_fg)
                    self.assertTrue(pixmap.save(os.path.join(tempfile.gettempdir(), f'TabEx-toast-{level}.png')))
                    self.app.sendEvent(toast, QEvent(QEvent.Enter))
                    self.assertFalse(toast._timer.isActive())
                    self.app.sendEvent(toast, QEvent(QEvent.Leave))
                    self.assertTrue(toast._timer.isActive())
                    toast.action_button.click()
                    action.assert_called_once_with()
                    self.assertFalse(toast._timer.isActive())
                    self.assertNotIn(toast, self.module._active_toasts)
                finally:
                    toast.close()

    def test_toasts_with_different_heights_do_not_overlap_after_dismissal(self):
        """长短通知按实际高度叠放，关闭底部通知后重排；新通知不会覆盖剩余提示。"""
        from PyQt5.QtWidgets import QWidget
        owner = QWidget()
        owner.resize(900, 700)
        self.addCleanup(owner.deleteLater)
        with patch_all('_active_toasts', []):
            toasts = []
            try:
                for message in ('长结果\n' * 4, '短结果'):
                    toasts.append(self.module.show_toast(owner, '文件任务', message,
                                                        action_text='打开位置', action=Mock()))
                self.app.processEvents()
                self.assertFalse(toasts[0].geometry().intersects(toasts[1].geometry()))
                old_position = toasts[1].pos()
                toasts[0].close()
                self.assertGreater(toasts[1].y(), old_position.y())
                toasts.append(self.module.show_toast(owner, '文件任务', '成功 3 项，失败 0 项',
                                                    action_text='打开位置', action=Mock()))
                self.assertFalse(toasts[1].geometry().intersects(toasts[2].geometry()))
                image = toasts[2].grab()
                self.assertFalse(image.isNull())
                self.assertTrue(image.save(os.path.join(tempfile.gettempdir(), 'TabEx-toast-check.png')))
            finally:
                for toast in list(self.module._active_toasts):
                    toast.close()

    def test_address_bar_mouse_and_edit_focus_activate_owning_pane(self):
        """鼠标点击路径栏、键盘进入编辑框都会激活所属侧，不改变当前目录。"""
        from PyQt5.QtTest import QTest
        from PyQt5.QtCore import QEvent
        from PyQt5.QtWidgets import QWidget, QStackedWidget
        stack = QStackedWidget()
        self.addCleanup(stack.deleteLater)
        pane = QWidget()
        stack.addWidget(pane)
        tabs = object()
        owner = types.SimpleNamespace(_all_groups=lambda: [(tabs, stack)], set_active_pane_to_group=Mock())
        pane.main_window = owner
        bar = self.module.SimplePathBar(pane)
        bar.set_path(r'C:\test')
        bar.activated.connect(lambda: self.module.FileExplorerTab._activate_path_bar(pane))
        QTest.mousePress(bar, Qt.LeftButton)
        owner.set_active_pane_to_group.assert_called_with(tabs)
        owner.set_active_pane_to_group.reset_mock()
        self.app.sendEvent(bar._edit, QEvent(QEvent.FocusIn))
        owner.set_active_pane_to_group.assert_called_once_with(tabs)
        self.assertEqual(bar._current_path, r'C:\test')

    def test_window_and_dialog_layouts_at_two_font_scales(self):
        """真实主窗口及搜索窗口在中英文、100%/150% 字号下布局不重叠并保存截图。

        主窗口使用空配置和内存书签，禁用延迟加载、Shell、全局快捷键轮询及持久化。
        截图位于系统临时目录 tabex-ui-checks；不等同于原生 Explorer 的端到端测试。
        """
        from PyQt5.QtGui import QFont
        from PyQt5.QtWidgets import QAbstractButton
        output = Path(tempfile.gettempdir()) / 'tabex-ui-checks'
        output.mkdir(exist_ok=True)
        original_font = self.app.font()
        original_language = self.module._app_language
        try:
            for language in ('zh', 'en'):
                for scale in (1.0, 1.5):
                    with self.subTest(language=language, scale=scale), tempfile.TemporaryDirectory() as directory, ExitStack() as patches:
                        self.module._set_app_language(language)
                        self.app.setFont(QFont('Segoe UI', round(9 * scale)))
                        config = {'enable_explorer_monitor': False, 'enable_title_shortcuts': False,
                                  'title_shortcuts': [], 'ai_chat': {'enabled': False, 'panel_visible': False}}
                        patches.enter_context(patch.object(self.module.MainWindow, 'load_config', return_value=config))
                        for method in ('ensure_default_bookmarks', '_delayed_initialization', '_check_shortcuts',
                                       '_start_shortcut_listener', '_maybe_auto_check_updates',
                                       'save_config', 'save_session_snapshot', 'save_pinned_tabs', '_setup_window_icon',
                                       'add_new_tab'):
                            patches.enter_context(patch.object(self.module.MainWindow, method))
                        manager = patches.enter_context(patch_all('BookmarkManager'))
                        manager.return_value.get_tree.return_value = {
                            'bookmark_bar': {'type': 'folder', 'children': [], 'id': '1'},
                            'other': {'type': 'folder', 'children': [], 'id': '2'}}
                        patches.enter_context(patch_all('get_app_data_path',
                                                          side_effect=lambda *parts: os.path.join(directory, *parts)))
                        patches.enter_context(patch_all('detect_everything', return_value=None))
                        patches.enter_context(patch_all('get_app_config_path',
                                                          side_effect=lambda *parts: os.path.join(directory, *parts)))
                        window = self.module.MainWindow()
                        window.server_socket = Mock()
                        search = self.module.SearchDialog(directory)
                        try:
                            width = 1000 if scale == 1 else 1280
                            window.resize(width, 700)
                            window.show()
                            window.file_tasks_button.click()
                            self.assertTrue(window._file_task_dock.isVisible())
                            window.show_file_tasks()
                            self.assertTrue(window._file_task_dock.isVisible())
                            window.file_tasks_button.click()
                            self.assertTrue(window._file_task_dock.isHidden())
                            window.file_tasks_button.click()
                            self.assertTrue(window._file_task_dock.isVisible())
                            window._file_task_dock.close()
                            self.assertTrue(window._file_task_dock.isHidden())
                            search.resize(680 if scale == 1 else 980, 580)
                            search.show()
                            self.app.processEvents()
                            buttons = [button for button in window.titlebar_widget.findChildren(QAbstractButton)
                                       if button.isVisibleTo(window.titlebar_widget)]
                            previous_right = -1
                            for button in sorted(buttons, key=lambda item: item.mapTo(window.titlebar_widget, item.rect().topLeft()).x()):
                                position = button.mapTo(window.titlebar_widget, button.rect().topLeft())
                                self.assertGreaterEqual(position.x(), previous_right)
                                self.assertLessEqual(position.x() + button.width(), window.titlebar_widget.width())
                                self.assertFalse(button.icon().isNull(), button.toolTip())
                                self.assertTrue(button.accessibleName())
                                previous_right = position.x() + button.width()
                            # 勾选项固定单行：窗口宽度不小于请求值，按需加宽以容纳整行。
                            self.assertGreaterEqual(search.width(), 680 if scale == 1 else 980)
                            self.assertEqual(search.width(), max(680 if scale == 1 else 980,
                                                                 search.minimumSizeHint().width()))
                            checks = (search.search_filename_cb, search.search_content_cb, search.match_case_cb,
                                      search.match_whole_word_cb, search.use_regex_cb)
                            self.assertEqual(len({check.geometry().top() for check in checks}), 1)
                            for control in (search.search_input, search.search_btn, search.stop_btn, search.path_input,
                                            search.ai_summary_btn):
                                self.assertTrue(search.rect().contains(control.geometry()))
                            self.assertIn('Ctrl+F', window.search_button.toolTip())
                            window.config['hotkey_bindings'] = {'search': 'Ctrl+E'}
                            window._apply_hotkey_bindings()
                            self.assertIn('Ctrl+E', window.search_button.toolTip())
                            self.assertIn('Ctrl+E', window.search_button.accessibleName())
                            window.config['hotkey_bindings'] = {}
                            window._apply_hotkey_bindings()
                            for name, widget in (('window', window), ('search', search)):
                                image = widget.grab()
                                self.assertFalse(image.isNull())
                                self.assertTrue(image.save(str(output / f'{name}-{language}-{scale}.png')))
                        finally:
                            search.close()
                            window.close()
                            window.deleteLater()
                            self.app.processEvents()
        finally:
            self.app.setFont(original_font)
            self.module._set_app_language(original_language)

    def test_search_options_fit_narrow_window_and_expose_active_filters(self):
        """常用选项保留在主界面，高级选项按需展开，收起后仍有摘要。"""
        with patch_all('detect_everything', return_value=None):
            dialog = self.module.SearchDialog(str(ROOT))
        try:
            dialog.resize(640, 520)
            dialog.show()
            self.app.processEvents()
            for checkbox in (dialog.search_filename_cb, dialog.search_content_cb, dialog.match_case_cb,
                             dialog.match_whole_word_cb, dialog.use_regex_cb):
                self.assertTrue(checkbox.isVisible())
                self.assertGreaterEqual(checkbox.width(), checkbox.sizeHint().width())
            self.assertFalse(dialog.file_type_input.isVisible())
            self.assertFalse(dialog.min_size_input.isVisible())
            self.assertFalse(dialog.use_everything_cb.isVisible())
            self.assertFalse(dialog.search_content_cb.isChecked())
            dialog.more_filters.click()
            self.app.processEvents()
            self.assertTrue(dialog.file_type_input.isVisible())
            self.assertTrue(dialog.modified_combo.isVisible())
            self.assertTrue(dialog.use_everything_cb.isVisible())
            dialog.min_size_input.setText('10KB')
            dialog.more_filters.click()
            self.assertIn('≥10KB', dialog.filter_summary.text())
            self.app.processEvents()
            self.assertLess(dialog.search_input.geometry().right(), dialog.search_btn.geometry().left())
            self.assertLess(dialog.search_btn.geometry().right(), dialog.stop_btn.geometry().left())
            for button in (dialog.search_btn, dialog.stop_btn, dialog.ai_summary_btn):
                self.assertTrue(dialog.rect().contains(button.geometry()))
            self.assertFalse(dialog.search_btn.icon().isNull())
            self.assertFalse(dialog.stop_btn.icon().isNull())
            self.assertEqual(dialog.file_type_input.text(), '')
            dialog._rebuild_presets_menu()
            next(a for a in dialog.presets_menu.actions() if a.text() == self.module.tr("工程源码（文件类型）")).trigger()
            self.assertEqual(dialog.file_type_input.text(), '*.c,*.h,*.xdm,*.arxml,*.xml')
            self.assertIn('*.arxml', dialog.filter_summary.text())
        finally:
            dialog.close()

    def test_toolbar_icons_and_scaled_dialog_layouts(self):
        """中英文及放大字号下检查真实工具栏/搜索/任务控件不越界，截图供人工复核。

        不创建原生 Explorer、不保存用户配置；布局模拟倍率并非真实多显示器 DPI 切换。
        """
        from PyQt5.QtCore import QSize, Qt
        from PyQt5.QtGui import QFont
        from PyQt5.QtWidgets import QWidget, QToolButton, QStyle
        module = self.module

        class Host(QWidget):
            create_custom_titlebar = module.MainWindow.create_custom_titlebar
            _populate_workspace_tools_menu = module.MainWindow._populate_workspace_tools_menu
            _update_task_indicator = module.MainWindow._update_task_indicator


        screenshot_dir = Path(tempfile.gettempdir()) / 'TabEx-ui-check'
        screenshot_dir.mkdir(exist_ok=True)
        saved_font = self.app.font()
        saved_language = module._app_language
        try:
            for language, scale in (('zh', 1.0), ('en', 1.5)):
                with self.subTest(language=language, scale=scale):
                    module._set_app_language(language)
                    font = QFont('Segoe UI', round(9 * scale))
                    self.app.setFont(font)
                    host = Host()
                    host.config = {'ai_chat': {'enabled': True}, 'title_shortcuts': []}
                    host.dpi_scale = scale
                    for name in (
                            'on_title_shortcut_dropped', 'open_title_shortcut', 'on_title_shortcuts_changed',
                            'refresh_title_shortcuts_ui', 'open_tortoisegit_log_current_tab',
                            'open_tortoisegit_commit_current_tab', 'open_git_bash_current_tab',
                            'open_cmd_current_tab', 'open_powershell_current_tab', 'open_calculator',

                            'go_back_current_tab', 'go_forward_current_tab', 'add_new_tab', 'reopen_closed_tab',
                            'show_search_dialog', 'show_file_tasks', 'toggle_file_tasks', 'show_directory_compare',
                            'preview_batch_rename', 'save_named_workspace', 'open_named_workspace',
                            'copy_selection_to_other_pane', 'move_selection_to_other_pane',
                            'undo_last_file_operation', 'calculate_selected_folder_size',
                            'delete_named_workspace', 'manage_named_workspaces',
                            'permanently_delete_selected', 'export_diagnostics',
                            'insert_tab_group_marker', 'toggle_split_view', 'show_bookmark_manager_dialog',
                            'show_settings_menu', 'toggle_chat_panel', 'show_screenshot_history',
                            'show_frequent_dirs', 'toggle_sync_browse'):
                        setattr(host, name, Mock())
                    host.configure_external_tools = Mock()
                    host._rebuild_external_tools_menu = Mock()
                    layout = QVBoxLayout(host)
                    host.create_custom_titlebar(layout)
                    self.assertEqual(host.worktime_button.toolButtonStyle(), Qt.ToolButtonIconOnly)
                    self.assertFalse(host.worktime_button.icon().isNull())
                    self.assertEqual(host.worktime_button.width(), host.worktime_button.height())
                    host.resize(int(1000 * scale), int(80 * scale))
                    host.show()
                    search = None
                    panel = None
                    try:
                        self.app.processEvents()
                        host._refresh_titlebar_layout_now = Mock()
                        for enabled in (False, True, False):
                            host.config['enable_tortoisegit_buttons'] = enabled
                            module.MainWindow.apply_tortoisegit_buttons_config(host)
                            self.assertTrue(host.git_bash_button.isVisible())
                            self.assertEqual(host.git_log_button.isVisible(), enabled)
                            self.assertEqual(host.git_commit_button.isVisible(), enabled)
                        host.config['enable_tortoisegit_buttons'] = True
                        module.MainWindow.apply_tortoisegit_buttons_config(host)
                        self.app.processEvents()
                        # 四个终端/工具按钮直接展开在标题栏上，一键打开，不再收进下拉菜单
                        for name, handler in (('cmd_button', 'open_cmd_current_tab'),
                                              ('powershell_button', 'open_powershell_current_tab'),
                                              ('git_bash_button', 'open_git_bash_current_tab'),
                                              ('calculator_button', 'open_calculator')):
                            button = getattr(host, name)
                            self.assertTrue(button.isVisible(), name)
                            self.assertIsNone(getattr(button, 'menu', lambda: None)(), name)
                            button.click()
                            getattr(host, handler).assert_called_once_with()
                        self.assertFalse(hasattr(host, 'terminal_button'))

                        host._get_current_tab_launch_dir = Mock(return_value=str(screenshot_dir))
                        with patch_all('launch_shell_tool') as launch:
                            module.MainWindow.open_git_bash_current_tab(host)
                        launch.assert_called_once_with('git-bash', str(screenshot_dir))
                        buttons = [getattr(host, name) for name in (
                            'git_log_button', 'git_commit_button', 'cmd_button',
                            'powershell_button', 'git_bash_button', 'calculator_button', 'back_button', 'forward_button',
                            'add_tab_button', 'reopen_tab_button', 'search_button',
                            'workspace_tools_button', 'file_tasks_button', 'insert_group_btn', 'split_view_btn',
                            'bookmark_button', 'settings_button', 'ai_chat_btn')]
                        for button in buttons:
                            self.assertFalse(button.icon().isNull(), button.toolTip())
                            self.assertTrue(button.toolTip())
                            self.assertTrue(host.titlebar_widget.rect().contains(button.geometry()), button.toolTip())
                            if button is not host.file_tasks_button:
                                self.assertEqual(button.size(), QSize(int(32 * scale), int(32 * scale)))
                        visible_buttons = [button for button in buttons if button.isVisible()]
                        for previous, following in zip(visible_buttons, visible_buttons[1:]):
                            self.assertLess(previous.geometry().right(), following.geometry().left())
                        self.assertTrue(host.grab().save(str(screenshot_dir / f'toolbar-{language}.png')))
                        with patch_all('detect_everything', return_value=None):
                            search = module.SearchDialog(str(screenshot_dir))
                        search.resize(int(700 * scale), int(520 * scale))
                        search.show()
                        search.match_case_cb.setChecked(True)
                        self.app.processEvents()
                        label = getattr(search, 'search_label', None) or search.layout().itemAt(0).layout().itemAt(0).widget()
                        self.assertGreaterEqual(label.width(), label.fontMetrics().horizontalAdvance(label.text()))
                        for checkbox in (search.search_filename_cb, search.search_content_cb, search.match_case_cb,
                                         search.match_whole_word_cb, search.use_regex_cb):
                            self.assertTrue(search.rect().contains(checkbox.geometry()), checkbox.text())
                        self.assertTrue(search.grab().save(str(screenshot_dir / f'search-{language}.png')))
                        panel = module.FileTaskPanel(None)
                        panel.resize(int(960 * scale), int(400 * scale))
                        row = QTreeWidgetItem([module.tr('复制'), r'C:\work\destination',
                                              module.tr('{}：成功 {} 项，失败 {} 项').format(module.tr('部分失败'), 8, 2),
                                              '128 MB'])
                        row.setIcon(2, panel.style().standardIcon(QStyle.SP_MessageBoxWarning))
                        panel.table.addTopLevelItem(row)
                        panel.show()
                        self.app.processEvents()
                        self.assertGreaterEqual(panel.table.columnWidth(2),
                                                panel.table.fontMetrics().horizontalAdvance(row.text(2)) + 20)
                        for button in (panel.cancel_button, panel.open_button, panel.clear_button):
                            self.assertTrue(panel.rect().contains(button.geometry()))
                            self.assertGreaterEqual(button.width(), button.fontMetrics().horizontalAdvance(button.text()) + 20)
                        self.assertTrue(panel.grab().save(str(screenshot_dir / f'tasks-{language}.png')))
                    finally:
                        if search is not None:
                            search.close()
                        if panel is not None:
                            panel.close()
                            panel.deleteLater()
                        host.close()
                        host.deleteLater()
        finally:
            module._set_app_language(saved_language)
            self.app.setFont(saved_font)

    def test_tools_menu_groups_danger_and_preserves_actions(self):
        """工具菜单按功能分组，并保留原操作连接。"""
        from PyQt5.QtWidgets import QMenu, QToolButton
        from tabexplorer import theme as _menu_theme
        from tabexplorer.commands import menu_commands
        callbacks = {name: Mock() for name in (
            'show_file_tasks', 'show_directory_compare', 'preview_batch_rename', 'save_named_workspace',
            'copy_selection_to_other_pane', 'move_selection_to_other_pane', 'undo_last_file_operation',
            'calculate_selected_folder_size',
            'open_named_workspace', 'delete_named_workspace', 'manage_named_workspaces',
            'permanently_delete_selected', 'export_diagnostics',
            'check_for_updates', 'start_screenshot', 'show_screenshot_history', 'show_frequent_dirs',
            'toggle_sync_browse',
            'configure_external_tools', '_rebuild_external_tools_menu', '_open_windows_tool')}
        owner = types.SimpleNamespace(style=self.app.style, config={}, **callbacks)
        menu = QMenu()
        self.addCleanup(menu.deleteLater)
        self.module.MainWindow._populate_workspace_tools_menu(owner, menu)
        submenus = {action.text(): action.menu() for action in menu.actions() if action.menu() is not None}
        self.assertEqual(list(submenus), ['文件操作', '撤销与恢复', '视图与分屏', '截图历史与工时', '外部工具',
                                          '终端与启动工具', '系统工具', '帮助与诊断'])
        files = [action.text() for action in submenus['文件操作'].actions()]
        self.assertEqual(files[files.index('危险操作') + 1:], ['永久删除选中项...'])
        # 1080p 屏幕 150% 缩放时可用高度约 688：一级菜单和最长的子菜单都不超过其三分之二
        _menu_theme.apply_menu_style(menu)
        for candidate in (menu, submenus['文件操作']):
            candidate.ensurePolished()
            self.assertLessEqual(candidate.sizeHint().height(), 688 * 2 // 3)
        by_label = {action.text(): action for _label, action in menu_commands(menu)}
        for action in menu.actions():
            if not action.isSeparator():
                self.assertFalse(action.icon().isNull(), action.text())
        for sub_action in owner.external_tools_menu.actions():
            if not sub_action.isSeparator():
                self.assertFalse(sub_action.icon().isNull(), sub_action.text())
        # 切换主题后刷新菜单图标，所有图标仍保持有效
        from tabexplorer import theme as _theme
        saved_theme = _theme._current.id
        try:
            _theme.set_theme('dark')
            self.module._refresh_menu_action_icons(menu)
            for action in menu.actions():
                if not action.isSeparator():
                    self.assertFalse(action.icon().isNull(), action.text())
        finally:
            _theme.set_theme(saved_theme)
            self.module._refresh_menu_action_icons(menu)
        for label, target, name in (
                ('打开设备管理器', 'devmgmt.msc', '设备管理器'),
                ('打开高级系统设置', 'SystemPropertiesAdvanced.exe', '高级系统设置')):
            by_label[label].trigger()
            callbacks['_open_windows_tool'].assert_called_with(target, name)
        owner.frequent_dirs_action.trigger()
        callbacks['show_frequent_dirs'].assert_called_once()
        self.assertIn('Ctrl+J', owner.frequent_dirs_action.text())
        self.assertTrue(owner.sync_browse_action.isCheckable())
        owner.screenshot_action.trigger()
        callbacks['start_screenshot'].assert_called_once_with(250)
        by_label['截图历史图库'].trigger()
        callbacks['show_screenshot_history'].assert_called_once()
        workspace_action = next(action for action in menu.actions() if action.text() == '工作区')
        self.assertIsNone(workspace_action.menu())
        workspace_action.trigger()
        callbacks['manage_named_workspaces'].assert_called_once()
        owner.external_tools_menu.actions()[0].trigger()
        callbacks['configure_external_tools'].assert_called_once()
        owner.export_diagnostics_action.trigger()
        callbacks['export_diagnostics'].assert_called_once()
        by_label['检查更新...'].trigger()
        callbacks['check_for_updates'].assert_called_once_with(manual=True)
        owner.file_tasks_button = QToolButton()
        self.addCleanup(owner.file_tasks_button.deleteLater)
        owner._file_task_panel = types.SimpleNamespace(task_counts=lambda: (2, 1), task_item_counts=lambda: (3, 1))
        self.module.MainWindow._update_task_indicator(owner)
        self.assertEqual(owner.file_tasks_button.text(), '2')
        self.assertIn('运行 2，失败 1', owner.file_tasks_button.toolTip())
        self.assertIn('运行 2，失败 1', owner.file_tasks_action.text())

    def test_windows_tools_launch_and_report_errors(self):
        import tabexplorer.mainwindow as mainwindow
        owner = object()
        for target, name in (('devmgmt.msc', '设备管理器'),
                             ('SystemPropertiesAdvanced.exe', '高级系统设置')):
            with self.subTest(target=target), \
                    patch.object(mainwindow.os, 'startfile') as startfile, \
                    patch.object(mainwindow, 'show_toast') as toast:
                mainwindow.MainWindow._open_windows_tool(owner, target, name)
                startfile.assert_called_once_with(target)
                toast.assert_not_called()
                startfile.side_effect = OSError('launch failed')
                mainwindow.MainWindow._open_windows_tool(owner, target, name)
                toast.assert_called_once_with(owner, mainwindow.tr('错误'),
                                              mainwindow.tr('无法打开 {}: {}').format(name, 'launch failed'),
                                              level='error')

    def test_tab_labels_disambiguate_paths_duplicates_and_roots_without_io(self):
        """标签标题仅显示路径最后一级，根目录和特殊目录可读；不访问磁盘。"""
        paths = [r'C:\alpha\src', r'C:\beta\src', r'C:\alpha\Sdkra2\pkg', 'D:\\', 'shell:RecycleBinFolder']
        with patch.object(os, 'scandir', side_effect=AssertionError('UI disk scan')), \
                patch.object(os.path, 'exists', side_effect=AssertionError('UI disk stat')):
            labels = self.module._tab_display_labels(paths)
        self.assertEqual(labels, ['src', 'src', 'pkg', 'D:\\', '回收站'])

    def test_shortcut_hint_compacts_without_losing_drop_target(self):
        from PyQt5.QtCore import QMimeData, QPointF, QUrl
        from PyQt5.QtGui import QDropEvent
        bar = self.module.TitleShortcutBar()
        self.addCleanup(bar.deleteLater)
        bar.set_shortcuts([])
        self.assertEqual(bar._hint_label.text(), self.module.tr('+ 拖入应用或快捷方式'))
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / 'tool.exe'
            path.touch()
            bar.set_shortcuts([str(path)])
            hint = bar._hint_label
            self.assertEqual(hint.text(), '+')
            self.assertTrue(hint.acceptDrops())
            self.assertEqual(hint.toolTip(), self.module.tr('+ 拖入应用或快捷方式'))
            received = []
            bar.shortcutDropped.connect(received.append)
            mime = QMimeData()
            mime.setUrls([QUrl.fromLocalFile(str(path))])
            event = QDropEvent(QPointF(1, 1), Qt.CopyAction, mime, Qt.LeftButton, Qt.NoModifier)
            self.assertTrue(bar.eventFilter(hint, event))
            self.assertEqual([os.path.normcase(os.path.normpath(item)) for item in received],
                             [os.path.normcase(os.path.normpath(str(path)))])
        bar.set_shortcuts([])
        self.assertEqual(bar._hint_label.text(), self.module.tr('+ 拖入应用或快捷方式'))

    def test_toolbar_fallback_icons_are_distinct_and_render_without_native_apps(self):
        """程序未安装时使用本地SVG，所有工具图标可渲染且不同操作不再共用通用图标。"""
        from PyQt5.QtWidgets import QToolButton, QStyle
        button = QToolButton()
        self.addCleanup(button.deleteLater)
        images = {}
        with patch_all('_native_tool_executable', return_value=None), \
                patch.dict(self.module._TOOL_NATIVE_CACHE, {}, clear=True):
            for name in self.module._TOOL_ICON_FILES:
                self.module._set_tool_icon(button, name, QStyle.SP_FileIcon, 24)
                image = button.icon().pixmap(24, 24).toImage()
                self.assertFalse(image.isNull(), name)
                pixels = tuple(image.pixel(x_pos, y_pos) for y_pos in range(image.height())
                               for x_pos in range(image.width()))
                self.assertTrue(any(image.pixelColor(x_pos, y_pos).alpha() for y_pos in range(image.height())
                                    for x_pos in range(image.width())), name)
                self.assertNotIn(pixels, images.values(), name)
                images[name] = pixels

    def test_native_program_icons_are_cached_and_tortoise_commit_is_distinct(self):
        """读取本机EXE图标但不启动程序；缺少安装时使用后备图标，提取成功则缓存并区分提交入口。"""
        from PyQt5.QtGui import QIcon, QPixmap, QColor
        from PyQt5.QtWidgets import QToolButton, QStyle
        pixmap = QPixmap(32, 32)
        pixmap.fill(QColor('#a72942'))
        native = QIcon(pixmap)
        button = QToolButton()
        self.addCleanup(button.deleteLater)
        with patch.dict(self.module._TOOL_NATIVE_CACHE, {}, clear=True), \
                patch_all('_native_tool_executable', return_value='local-program.exe'), \
                patch.object(self.module.TitleShortcutBar, '_extract_icon_fast', return_value=native) as extract:
            self.module._set_tool_icon(button, 'app-tortoisegit-log', QStyle.SP_FileIcon, 32)
            plain = button.icon().pixmap(32, 32).toImage()
            self.module._set_tool_icon(button, 'app-tortoisegit-commit', QStyle.SP_FileIcon, 32)
            commit = button.icon().pixmap(32, 32).toImage()
            extract.assert_called_once_with('local-program.exe')
            self.assertEqual(plain.pixelColor(0, 0), commit.pixelColor(0, 0))
            self.assertNotEqual(plain, commit)
        for program in ('cmd', 'powershell', 'git-bash', 'tortoisegit'):
            with self.subTest(program=program):
                path = self.module._native_tool_executable(program)
                if path:
                    icon = self.module.TitleShortcutBar._extract_icon_fast(path)
                    self.assertIsNotNone(icon)
                    self.assertFalse(icon.isNull())

    def test_shortcut_icons_share_the_same_visual_size(self):
        """来源不同的程序图标（自带透明留边、只有小尺寸、非正方形）统一后在同一尺寸下占满同样大小，比例不变。"""
        from PyQt5.QtGui import QColor, QIcon, QImage, QPixmap
        from PyQt5.QtCore import QRect

        def icon_with(canvas, glyph):
            pixmap = QPixmap(canvas, canvas)
            pixmap.fill(QColor(0, 0, 0, 0))
            image = pixmap.toImage()
            image.fill(QColor(0, 0, 0, 0))
            for y_pos in range(glyph.top(), glyph.bottom() + 1):
                for x_pos in range(glyph.left(), glyph.right() + 1):
                    image.setPixelColor(x_pos, y_pos, QColor('#2b7cd3'))
            return QIcon(QPixmap.fromImage(image))

        padded = icon_with(48, QRect(12, 12, 24, 24))
        small = icon_with(16, QRect(0, 0, 16, 16))
        portrait = icon_with(32, QRect(8, 0, 16, 32))
        for size in (16, 24):
            with self.subTest(size=size):
                extents = []
                for icon in (padded, small, portrait):
                    image = self.module.uniform_icon(icon).pixmap(size, size).toImage()
                    image = image.convertToFormat(QImage.Format_ARGB32)
                    self.assertEqual((image.width(), image.height()), (size, size))
                    left, top, right, bottom = self.module._opaque_bounds(image)
                    extents.append((right - left + 1, bottom - top + 1))
                self.assertEqual(extents[0], (size, size))
                self.assertEqual(extents[1], (size, size))
                self.assertEqual(extents[2], (size // 2, size))
        self.assertTrue(self.module.uniform_icon(QIcon()).isNull())

    def test_icon_assets_resolve_from_onefile_bundle_directory(self):
        """模拟单文件EXE资源目录，图标从包内icons加载而不是依赖源码目录；缺失时仍有后备。"""
        from PyQt5.QtWidgets import QToolButton, QStyle
        with tempfile.TemporaryDirectory() as directory:
            asset_dir = Path(directory) / 'icons'
            asset_dir.mkdir()
            shutil.copyfile(ROOT / 'icons' / 'bot.svg', asset_dir / 'bot.svg')
            with patch.object(self.module.sys, '_MEIPASS', directory, create=True), \
                    patch.dict(self.module._TOOL_ASSET_CACHE, {}, clear=True):
                icon = self.module._tool_asset_icon('bot')
                self.assertFalse(icon.pixmap(24, 24).isNull())
                # 缓存键可能是路径本身，或在深色主题下为 (路径, 着色)；只检查来源路径
                cached = {key[0] if isinstance(key, tuple) else key for key in self.module._TOOL_ASSET_CACHE}
                self.assertIn(str(asset_dir / 'bot.svg'), cached)
                button = QToolButton()
                try:
                    with patch_all('_tool_asset_icon', return_value=self.module.QIcon()):
                        self.module._set_tool_icon(button, 'preferences-system', QStyle.SP_FileDialogInfoView)
                        self.assertFalse(button.icon().isNull())
                finally:
                    button.deleteLater()

    def test_tab_close_button_keeps_geometry_on_hover(self):
        """关闭按钮使用图标并固定预留区域，悬停不改变标签矩形或按钮对象。"""
        from PyQt5.QtTest import QTest
        from PyQt5.QtCore import QPoint
        bar = self.module.CustomTabBar()
        self.addCleanup(bar.deleteLater)
        bar.addTab('alpha')
        bar.addTab('beta')
        bar.resize(400, 34)
        bar.show()
        self.app.processEvents()
        before = bar.tabRect(0)
        button = bar.tabButton(0, bar.RightSide)
        self.assertFalse(button.icon().isNull())
        QTest.mouseMove(bar, before.center())
        QTest.mouseMove(bar, QPoint(390, 15))
        self.assertEqual(bar.tabRect(0), before)
        self.assertIs(bar.tabButton(0, bar.RightSide), button)
        bar.close()

    def test_middle_click_closes_the_clicked_tab(self):
        """中键点击标签时关闭该标签（作用于所属标签组），空白处中键不关闭任何标签。"""
        from PyQt5.QtCore import QPoint
        from PyQt5.QtTest import QTest
        bar = self.module.CustomTabBar()
        self.addCleanup(bar.deleteLater)
        bar.main_window = Mock(dpi_scale=1.0, config={})
        bar.owner_tabwidget = Mock()
        for title in ('alpha', 'beta'):
            bar.addTab(title)
        bar.setExpanding(False)
        bar.resize(400, 34)
        bar.show()
        self.app.processEvents()
        QTest.mouseClick(bar, Qt.MiddleButton, Qt.NoModifier, bar.tabRect(1).center())
        bar.main_window.close_tab.assert_called_once_with(1, target_tabwidget=bar.owner_tabwidget)
        self.assertLess(bar.tabRect(1).right() + 10, bar.width())
        QTest.mouseClick(bar, Qt.MiddleButton, Qt.NoModifier, QPoint(bar.tabRect(1).right() + 10, 15))
        bar.main_window.close_tab.assert_called_once()
        bar.close()

    def test_git_summary_starts_with_repository_name(self):
        """Git 卡片使用纯文本仓库名、分支和改动统计。"""
        import subprocess
        import tabexplorer.workers as workers_mod
        output = subprocess.CompletedProcess(['git'], 0, '## main...origin/main\n M a.py\n?? b.txt\n', '')
        worker = self.module.GitStatusWorker(r'C:\code\R&D\src', r'C:\code\R&D', 'git')
        results = []
        worker.completed.connect(lambda *values: results.append(values))
        with patch.object(workers_mod, '_run_git_status_command', return_value=(output, False, False)) as run:
            worker.run()
        self.assertEqual(run.call_args.args[0][:3], ['git', '--no-optional-locks', 'status'])
        summary = results[0][2]
        self.assertEqual(summary.title, 'R&D')
        self.assertEqual(summary.rows, (('分支', 'main'), ('暂存', '0'), ('修改', '1'), ('未跟踪', '1')))
        self.assertEqual(summary.success_rows, ('暂存',))
        self.assertEqual(summary.critical_rows, ('修改',))
        self.assertEqual(summary.warning_rows, ('未跟踪',))

        from tabexplorer import i18n
        language = i18n._app_language
        try:
            i18n._set_app_language('en')
            results.clear()
            with patch.object(workers_mod, '_run_git_status_command', return_value=(output, False, False)):
                worker.run()
            summary = results[0][2]
            self.assertEqual(summary.rows, (('Branch', 'main'), ('Staged', '0'), ('Modified', '1'), ('Untracked', '1')))
        finally:
            i18n._set_app_language(language)

    def test_split_indicator_tracks_active_side_without_resizing(self):
        """切换左右操作侧只切换标签与地址栏强调；关闭分屏后恢复单侧样式，尺寸不变。"""
        from PyQt5.QtWidgets import QWidget, QTabWidget, QStackedWidget
        groups = []
        panes = []
        for _index in range(2):
            tabs, stack = QTabWidget(), QStackedWidget()
            self.addCleanup(tabs.deleteLater)
            self.addCleanup(stack.deleteLater)
            pane = QWidget()
            pane.path_bar = self.module.SimplePathBar(pane)
            pane.path_bar.resize(500, 30)
            stack.addWidget(pane)
            tabs.addTab(QWidget(), 'test')
            groups.append((tabs, stack))
            panes.append(pane)
        owner = types.SimpleNamespace(content_stack=groups[0][1], _split_active=True,
                                      _all_groups=lambda: groups, get_active_pane=lambda: panes[1],
                                      _refresh_context_actions=Mock())
        before = [pane.path_bar.size() for pane in panes]
        update = self.module.MainWindow._update_active_pane_indicator
        update(owner)
        self.assertFalse(groups[0][0].tabBar().property('activePane'))
        self.assertTrue(groups[1][0].tabBar().property('activePane'))
        self.assertEqual([pane.path_bar._pane_active for pane in panes], [False, True])
        for pane, token in zip(panes, ('pane-inactive-border', 'focus-border')):
            image = pane.path_bar.grab().toImage()
            self.assertEqual(image.pixelColor(5, image.height() - 1).name(), self.module.qcolor(token).name())
        owner.get_active_pane = lambda: panes[0]
        update(owner)
        self.assertEqual([pane.path_bar._pane_active for pane in panes], [True, False])
        self.assertEqual([pane.path_bar.size() for pane in panes], before)
        owner._split_active = False
        update(owner)
        self.assertFalse(panes[0].path_bar._split_indicator)

    def test_pathbar_inline_copy_up_actions_and_context_menu(self):
        """地址栏内置快捷复制与返回上级按钮可点击，右键提供路径复制/编辑/新标签打开菜单。"""
        from PyQt5.QtCore import QPoint
        from PyQt5.QtGui import QContextMenuEvent
        from PyQt5.QtTest import QTest
        with tempfile.TemporaryDirectory() as tmp:
            child = Path(tmp) / 'sub'
            child.mkdir()
            bar = self.module.SimplePathBar()
            self.addCleanup(bar.deleteLater)
            bar.resize(520, 36)
            bar.set_path(str(child))
            bar.show()
            self.app.processEvents()
            actions = {r['kind']: r for r in bar._action_regions}
            self.assertIn('copy', actions)
            self.assertIn('up', actions)
            copy_pt = QPoint(int((actions['copy']['x0'] + actions['copy']['x1']) / 2), bar.height() // 2)
            clipboard = Mock()
            with patch.object(QApplication, 'clipboard', return_value=clipboard), patch('tabexplorer.widgets.show_toast'):
                QTest.mouseClick(bar, Qt.LeftButton, Qt.NoModifier, copy_pt)
            clipboard.setText.assert_called_once_with(str(child))
            navigated = []
            bar.pathChanged.connect(navigated.append)
            up_pt = QPoint(int((actions['up']['x0'] + actions['up']['x1']) / 2), bar.height() // 2)
            QTest.mouseClick(bar, Qt.LeftButton, Qt.NoModifier, up_pt)
            self.assertEqual(navigated, [str(Path(tmp))])
            with patch('tabexplorer.pathbar.exec_menu') as execute:
                bar.contextMenuEvent(QContextMenuEvent(QContextMenuEvent.Mouse, bar.rect().center(), bar.mapToGlobal(bar.rect().center())))
            menu_texts = [a.text() for a in execute.call_args.args[0].actions() if not a.isSeparator()]
            self.assertIn(self.module.tr('复制路径'), menu_texts)
            self.assertIn(self.module.tr('编辑地址'), menu_texts)
            self.assertIn(self.module.tr('返回上级目录'), menu_texts)

    def test_search_dialog_live_result_filter_and_model_preservation(self):
        """搜索结果表支持即时关键字过滤，清空过滤后恢复完整结果。"""
        with patch_all('detect_everything', return_value=None), tempfile.TemporaryDirectory() as tmp:
            dialog = self.module.SearchDialog(tmp)
            self.addCleanup(dialog.deleteLater)
            self.addCleanup(dialog.close)
            dialog.result_model.append_results([
                {'name': 'main.py', 'file_type': 'PY', 'date': '', 'size': '1 KB', 'path': str(Path(tmp) / 'main.py')},
                {'name': 'readme.md', 'file_type': 'MD', 'date': '', 'size': '2 KB', 'path': str(Path(tmp) / 'readme.md')},
                {'name': 'utils.py', 'file_type': 'PY', 'date': '', 'size': '3 KB', 'path': str(Path(tmp) / 'utils.py')},
            ])
            self.assertEqual(dialog.result_model.rowCount(), 3)
            dialog.result_filter_input.setText('.py')
            self.assertEqual(dialog.result_model.rowCount(), 2)
            self.assertEqual(dialog.result_model.total_count(), 3)
            self.assertEqual([dialog.result_model.path_for_row(i) for i in range(2)],
                             [str(Path(tmp) / 'main.py'), str(Path(tmp) / 'utils.py')])
            dialog.result_filter_input.setText('')
            self.assertEqual(dialog.result_model.rowCount(), 3)

    def test_new_power_user_shortcuts_and_create_new_file(self):
        """验证 Ctrl+L 聚焦地址栏、Ctrl+Shift+D 复制标签、F6 切换分屏、快速新建空白文件及非法名拦截。"""
        from PyQt5.QtWidgets import QInputDialog
        with tempfile.TemporaryDirectory() as tmp:
            pane = types.SimpleNamespace(
                current_path=tmp,
                path_bar=Mock(),
                refresh_view=Mock(),
                select_file_in_explorer=Mock(),
            )
            split_pane = types.SimpleNamespace(current_path=tmp, path_bar=Mock())
            owner = types.SimpleNamespace(
                config={},
                _split_active=True,
                tab_widget=object(),
                split_tab_widget=object(),
                get_active_pane=lambda: pane,
                _get_split_pane=lambda: split_pane,
                get_active_group_tabwidget=lambda: owner.tab_widget,
                _resolve_group=lambda tw: (tw, types.SimpleNamespace(widget=lambda _i: pane), False),
                duplicate_tab=Mock(return_value=1),
                set_active_pane_to_group=Mock(),
            )
            owner.tab_widget = types.SimpleNamespace(currentIndex=lambda: 0)
            self.assertTrue(self.module.MainWindow.focus_active_address_bar(owner))
            pane.path_bar.enter_edit_mode.assert_called_once()
            self.assertEqual(self.module.MainWindow.duplicate_current_tab(owner), 1)
            owner.duplicate_tab.assert_called_once_with(pane, owner.tab_widget)
            self.assertTrue(self.module.MainWindow.switch_active_pane(owner))
            owner.set_active_pane_to_group.assert_called_once_with(owner.split_tab_widget)

            with patch.object(QInputDialog, 'getText', return_value=('notes.md', True)), \
                    patch('tabexplorer.mainwindow.show_toast'):
                self.assertTrue(self.module.MainWindow.create_new_file_in_current_dir(owner))
            self.assertTrue((Path(tmp) / 'notes.md').is_file())
            pane.refresh_view.assert_called_once()

            with patch.object(QInputDialog, 'getText', return_value=('bad:name?.txt', True)), \
                    patch('tabexplorer.mainwindow.show_toast'):
                self.assertFalse(self.module.MainWindow.create_new_file_in_current_dir(owner))
            with patch.object(QInputDialog, 'getText', return_value=('notes.md', True)), \
                    patch('tabexplorer.mainwindow.show_toast'):
                self.assertFalse(self.module.MainWindow.create_new_file_in_current_dir(owner))

    def test_ui_font_avoids_legacy_simsun_and_prefers_modern_fluent_chain(self):
        """中文 Windows 下 GeneralFont 常返回 SimSun；ui_font 必须升级为 Segoe UI + Microsoft YaHei UI。"""
        from PyQt5.QtGui import QFont, QFontDatabase, QFontInfo
        from tabexplorer import theme
        with patch.object(QFontDatabase, 'systemFont', return_value=QFont('SimSun')):
            font = theme.ui_font()
        self.assertNotIn('SimSun', font.family())
        self.assertNotIn('宋体', QFontInfo(font).family())
        self.assertIn('Microsoft YaHei UI', font.families())

    def test_deferred_ui_font_replaces_boot_font_on_styled_and_custom_widgets(self):
        """首帧单字体（免字体回退扫描）在显示后换回正式字体：样式表控件、其子控件和地址栏都不残留首帧字体。"""
        from PyQt5.QtGui import QFont
        from PyQt5.QtWidgets import QFrame, QLabel, QWidget
        from tabexplorer import theme
        from tabexplorer.pathbar import SimplePathBar
        original = self.app.font()
        self.addCleanup(self.app.setFont, original)
        final = theme.ui_font()
        boot = theme.boot_font(final.pointSizeF())
        self.assertTrue(boot.styleStrategy() & QFont.NoFontMerging or boot == final)
        self.app.setFont(boot)
        window = QWidget()
        self.addCleanup(window.deleteLater)
        frame = QFrame(window)
        theme.bind_style(frame, 'QFrame{background:#ffffff;}')
        label = QLabel('标签 Tab', frame)
        bar = SimplePathBar(window)
        window.show()
        self.app.processEvents()
        theme.apply_deferred_ui_font(window, final)
        self.app.processEvents()
        for widget in (window, frame, label):
            self.assertEqual(widget.font().family(), final.family(), type(widget).__name__)
        self.assertEqual(bar.font().family(), final.family())
        self.assertGreaterEqual(bar.height(), 34)
        late = QLabel('🐢', frame)
        self.assertEqual(late.font().family(), final.family())
        self.assertFalse(late.font().styleStrategy() & QFont.NoFontMerging)

    def test_modern_menu_style_renders_full_height_section_headers(self):
        """apply_menu_style 保留 isSeparator() 语义，同时给带文本的节标题完整高度，不被压扁成 9px。"""
        from PyQt5.QtWidgets import QMenu
        from tabexplorer import theme
        menu = QMenu()
        self.addCleanup(menu.deleteLater)
        menu.addAction('Item A')
        sec = menu.addSection('文件操作')
        menu.addAction('Item B')
        theme.apply_menu_style(menu)
        menu.ensurePolished()
        self.assertTrue(sec.isSeparator())
        self.assertEqual(sec.text(), '文件操作')
        self.assertGreaterEqual(menu.actionGeometry(sec).height(), 24)

    def test_menu_marks_checked_items_that_also_have_icons(self):
        """可勾选且带图标的菜单项，勾选后外观必须变化，否则看不出开关状态。"""
        from PyQt5.QtGui import QIcon, QPixmap
        from PyQt5.QtWidgets import QMenu
        from tabexplorer import theme
        menu = QMenu()
        self.addCleanup(menu.deleteLater)
        pixmap = QPixmap(16, 16)
        pixmap.fill(Qt.red)
        action = menu.addAction(QIcon(pixmap), 'Bookmarks bar')
        action.setCheckable(True)
        theme.apply_menu_style(menu)
        unchecked = menu.grab().toImage()
        action.setChecked(True)
        self.assertNotEqual(unchecked, menu.grab().toImage())

    def test_settings_navigation_rows_do_not_overlap_after_early_layout(self):
        """显示前已计算过行距时，设置导航的选中框也不能覆盖下一项。"""
        from tabexplorer import theme
        self.addCleanup(self.app.setFont, self.app.font())
        self.app.setFont(theme.ui_font())
        with patch('tabexplorer.optional_components.component_installed', return_value=False):
            dialog = self.module.SettingsDialog({})
        self.addCleanup(dialog.deleteLater)
        dialog.setAttribute(Qt.WA_DontShowOnScreen, True)
        nav = dialog.settings_navigation
        nav.doItemsLayout()
        dialog.show()
        self.app.processEvents()
        for row in range(nav.count() - 1):
            nav.setCurrentRow(row)
            selected = nav.visualItemRect(nav.currentItem())
            following = nav.visualItemRect(nav.item(row + 1))
            self.assertLess(selected.bottom(), following.top(), nav.currentItem().text())

    def test_settings_search_reveals_shortcut_and_skips_disabled_pages(self):
        from PyQt5.QtTest import QTest
        from PyQt5.QtWidgets import QScrollArea
        with patch('tabexplorer.settings.ENABLE_AI_MCP', False), \
                patch('tabexplorer.optional_components.component_installed', return_value=False):
            dialog = self.module.SettingsDialog({})
        self.addCleanup(dialog.deleteLater)
        dialog.setAttribute(Qt.WA_DontShowOnScreen, True)
        dialog.show()
        self.app.processEvents()
        self.assertFalse(hasattr(dialog, 'ai_page'))
        self.assertFalse(hasattr(dialog, 'mcp_enabled_cb'))
        dialog.settings_search.setText('Ctrl+Alt+Z')
        self.app.processEvents()
        edit = dialog.hotkey_edits['screenshot']
        self.assertIs(dialog._setting_highlight.parentWidget(), edit)
        scroll = dialog._hotkey_group.findChild(QScrollArea)
        self.assertTrue(scroll.viewport().rect().contains(edit.mapTo(scroll.viewport(), edit.rect().center())))
        dialog.settings_search.setText('Ctrl+')
        QTest.keyClick(dialog.settings_search, Qt.Key_Down)
        self.assertEqual(dialog._setting_index, 1)
        QTest.keyClick(dialog.settings_search, Qt.Key_Escape)
        self.assertIsNone(dialog._setting_highlight)
        self.assertTrue(dialog.isVisible())
        dialog.close()

    def test_settings_selected_states_use_neutral_colors(self):
        """Light Modern / Dark Modern 下设置导航、下拉列表和勾选框的选中底色为中性色，不再是高饱和蓝。"""
        from tabexplorer import theme
        with patch('tabexplorer.optional_components.component_installed', return_value=False):
            dialog = self.module.SettingsDialog({})
        self.addCleanup(dialog.deleteLater)
        saved = theme.current_theme_id()
        self.addCleanup(theme.set_theme, saved)
        dialog.setAttribute(Qt.WA_DontShowOnScreen, True)
        dialog.show()
        for theme_id in ('light', 'dark'):
            theme.set_theme(theme_id)
            self.app.processEvents()
            nav = dialog.settings_navigation
            rect = nav.visualItemRect(nav.currentItem())
            combo = dialog.theme_combo
            combo.view().window().setAttribute(Qt.WA_DontShowOnScreen, True)
            combo.showPopup()
            self.app.processEvents()
            row = combo.view().visualRect(combo.view().currentIndex())
            samples = {
                'navigation': nav.viewport().grab().toImage().pixelColor(rect.right() - 12, rect.center().y()),
                'dropdown': combo.view().viewport().grab().toImage().pixelColor(row.right() - 6, row.center().y()),
                'checkbox': theme.qcolor('check-active-bg'),
            }
            combo.hidePopup()
            for name, color in samples.items():
                spread = max(color.getRgb()[:3]) - min(color.getRgb()[:3])
                self.assertLessEqual(spread, 24, (theme_id, name, color.name()))

    def test_settings_dialog_uses_unified_typography_without_hardcoded_11pt_overrides(self):
        """设置窗口所有复选框不再保留割裂的 11pt 内联样式，统一由 DIALOG_CSS 管理字号与配色。"""
        from PyQt5.QtWidgets import QCheckBox
        with patch('tabexplorer.optional_components.component_installed', return_value=False):
            dialog = self.module.SettingsDialog({})
        self.addCleanup(dialog.deleteLater)
        checkboxes = dialog.findChildren(QCheckBox)
        self.assertTrue(checkboxes)
        for cb in checkboxes:
            self.assertNotIn('11pt', cb.styleSheet(), cb.text())

    def test_input_dialog_hides_context_help_and_localizes_standard_buttons(self):
        """标准输入对话框不显示标题栏问号按钮，且中文界面显示“确定/取消”、英文界面显示“OK/Cancel”。"""
        from PyQt5.QtWidgets import QDialogButtonBox, QInputDialog
        from tabexplorer import i18n
        saved = i18n._app_language
        try:
            i18n._set_app_language('zh')
            dlg_zh = QInputDialog()
            self.addCleanup(dlg_zh.deleteLater)
            dlg_zh.setWindowTitle(i18n.tr('快捷定位'))
            dlg_zh.setLabelText(i18n.tr('请输入要检索的文件或文件夹关键字：'))
            dlg_zh.show()
            self.app.processEvents()
            self.assertFalse(bool(dlg_zh.windowFlags() & Qt.WindowContextHelpButtonHint))
            bb_zh = dlg_zh.findChild(QDialogButtonBox)
            self.assertEqual([b.text() for b in bb_zh.buttons()], ['确定', '取消'])
            dlg_zh.close()

            i18n._set_app_language('en')
            dlg_en = QInputDialog()
            self.addCleanup(dlg_en.deleteLater)
            dlg_en.show()
            self.app.processEvents()
            self.assertFalse(bool(dlg_en.windowFlags() & Qt.WindowContextHelpButtonHint))
            bb_en = dlg_en.findChild(QDialogButtonBox)
            self.assertEqual([b.text() for b in bb_en.buttons()], ['OK', 'Cancel'])
            dlg_en.close()
        finally:
            i18n._set_app_language(saved)

    def test_inactive_tab_close_buttons_stay_hidden_until_hovered_or_active(self):
        """非活动且未悬停的标签不显示关闭图标，活动或悬停时显示，同时保持标签几何不变。"""
        from PyQt5.QtTest import QTest
        bar = self.module.CustomTabBar()
        self.addCleanup(bar.deleteLater)
        bar.addTab('first')
        bar.addTab('second')
        bar.setCurrentIndex(0)
        bar.resize(400, 34)
        bar.show()
        self.app.processEvents()
        btn0 = bar.tabButton(0, bar.RightSide)
        btn1 = bar.tabButton(1, bar.RightSide)
        self.assertGreater(btn0._close_opacity.opacity(), 0.5)
        self.assertEqual(btn1._close_opacity.opacity(), 0.0)
        rect1 = bar.tabRect(1)
        from PyQt5.QtCore import QEvent, QPointF
        from PyQt5.QtGui import QMouseEvent
        move = QMouseEvent(QEvent.MouseMove, QPointF(rect1.center()), Qt.NoButton, Qt.NoButton, Qt.NoModifier)
        self.app.sendEvent(bar, move)
        self.app.processEvents()
        self.assertGreater(btn1._close_opacity.opacity(), 0.5)
        self.assertEqual(bar.tabRect(1), rect1)
        self.app.sendEvent(bar, QEvent(QEvent.Leave))
        self.app.processEvents()
        self.assertEqual(btn1._close_opacity.opacity(), 0.0)
        bar.close()

    def test_minimalist_bookmark_bar_removes_emoji_clutter_and_keeps_submenu_icons(self):
        """顶层书签栏使用纯净排版（无 Emoji 噪音与冗余方括号统计），子菜单保留矢量图标，详细信息放入提示。"""
        from PyQt5.QtWidgets import QWidget
        host = QWidget()
        self.addCleanup(host.deleteLater)
        mb = self.module.CustomMenuBar(host)
        host.menu_bar = mb
        host.bookmark_manager = types.SimpleNamespace(get_tree=lambda: {'bookmark_bar': {'children': [
            {'id': '1', 'type': 'url', 'name': '🖥️ 此电脑', 'url': 'shell:MyComputerFolder', 'builtin_id': 'computer'},
            {'id': '2', 'type': 'folder', 'name': '工作区', 'children': [
                {'id': '21', 'type': 'url', 'name': 'TabEx', 'url': r'D:\test\TabEx_github'},
            ]},
            {'id': '3', 'type': 'url', 'name': r'D:\work\Sdkra2\pkg', 'url': r'file:///D:/work/Sdkra2/pkg'},
            {'id': '4', 'type': 'url', 'name': '核心项目', 'url': '', 'is_group_separator': True,
             'group_color': '#3b82f6', 'group_collapsed': False},
        ]}})
        host.ensure_default_icons_on_bookmark_bar = lambda: None
        host._compute_effective_group_colors = lambda ch: {'3': '#3b82f6', '4': '#3b82f6'}
        host._count_group_member_map = lambda ch: {'4': 3}
        host._count_open_tabs_by_group_color = lambda: {'#3b82f6': 1}
        host._is_group_separator_node = lambda n: bool(n.get('is_group_separator'))
        host.open_bookmark_node = Mock()
        self.module.MainWindow.populate_bookmark_bar_menu(host)
        texts = [a.text() for a in mb.actions()]
        self.assertEqual(texts, ['此电脑', '工作区 ▾', 'pkg', '核心项目'])
        for action in mb.actions():
            self.assertTrue(action.icon().isNull(), action.text())
        self.assertIn('成员 3', mb.actions()[3].toolTip())
        sub_actions = mb.actions()[1].menu().actions()
        self.assertEqual(len(sub_actions), 1)
        self.assertEqual(sub_actions[0].text(), 'TabEx')
        self.assertFalse(sub_actions[0].icon().isNull())

    def test_tab_group_uses_bottom_rail_without_top_color_clash(self):
        """标签分类使用底部色轨而非顶线，避免与活动标签视觉通道冲突。"""
        from PyQt5.QtWidgets import QStackedWidget, QWidget
        from tabexplorer import tabbar, theme
        saved = theme._current.id
        try:
            theme.set_theme('light')
            host = QWidget()
            self.addCleanup(host.deleteLater)
            host.resize(500, 40)
            host.dpi_scale = 1.0
            host.config = {'show_tab_group_markers': True}
            cs = QStackedWidget(host)
            host._content_stack_for = lambda _tw: cs
            tw = tabbar.DragDropTabWidget(host)
            bar = tabbar.CustomTabBar(tw)
            bar.owner_tabwidget = tw
            bar.main_window = host
            tw.setTabBar(bar)
            bar.setExpanding(False)
            bar.setFixedHeight(34)
            for label, color in (('active', ''), ('grouped', '#2563eb')):
                pane = QWidget()
                pane.bookmark_group_color = color
                cs.addWidget(pane)
                tw.addTab(QWidget(), label)
            tw.setCurrentIndex(0)
            tw.resize(400, 34)
            host.show()
            self.app.processEvents()
            pixmap = bar.grab()
            img = pixmap.toImage()
            dpr = pixmap.devicePixelRatio()
            rect = bar.tabRect(1)
            cx = round(rect.center().x() * dpr)
            top_col = img.pixelColor(cx, round((rect.top() + 5) * dpr))
            bot_col = img.pixelColor(cx, round((rect.bottom() - 1) * dpr))
            # 底部为鲜明蓝色分组色轨，顶部不再出现同色高饱和顶线
            self.assertGreater(bot_col.blue() - bot_col.red(), 100)
            self.assertLess(top_col.blue() - top_col.red(), 40)
            host.close()
        finally:
            theme.set_theme(saved)

    @unittest.skipIf(os.environ.get('QT_QPA_PLATFORM') == 'offscreen', 'offscreen 平台不渲染文字')
    def test_tab_labels_render_left_aligned_not_centered(self):
        """短标签文字严格靠左绘制（位于标签左半部），不再被 Qt 默认居中。"""
        from tabexplorer import theme
        saved = theme._current.id
        try:
            theme.set_theme('light')
            bar = self.module.CustomTabBar()
            self.addCleanup(bar.deleteLater)
            bar.addTab('ab')
            bar.setCurrentIndex(0)
            bar.setExpanding(False)
            bar.resize(260, 34)
            bar.show()
            self.app.processEvents()
            pixmap = bar.grab()
            img = pixmap.toImage()
            dpr = pixmap.devicePixelRatio()
            rect = bar.tabRect(0)
            # 在标签中间行扫描深色文字像素，首个文字像素应靠近左边缘而非居中
            y_start = round((rect.top() + 8) * dpr)
            y_end = round((rect.bottom() - 6) * dpr)
            x_left = round((rect.left() + 4) * dpr)
            x_mid = round((rect.left() + rect.width() * 0.4) * dpr)
            ink_x = [
                x for x in range(x_left, x_mid)
                if any(img.pixelColor(x, y).red() < 150 for y in range(y_start, y_end))
            ]
            self.assertTrue(ink_x)
            self.assertLess(min(ink_x), round((rect.left() + 26) * dpr))
            bar.close()
        finally:
            theme.set_theme(saved)

    def test_toast_from_child_dialog_anchors_to_main_window_bottom_right(self):
        """子页面/弹窗触发的消息弹框统一锚定到主窗口右下角，不遮挡子窗口操作区。"""
        from PyQt5.QtWidgets import QDialog, QMainWindow
        main_win = QMainWindow()
        main_win.setGeometry(120, 80, 1000, 680)
        self.addCleanup(main_win.deleteLater)
        child_dlg = QDialog(main_win)
        child_dlg.setGeometry(140, 100, 380, 260)
        self.addCleanup(child_dlg.deleteLater)
        main_win.show()
        child_dlg.show()
        self.app.processEvents()
        with patch_all('_active_toasts', []):
            toast = self.module.show_toast(child_dlg, '已保存', '书签已保存', level='success')
            try:
                self.app.processEvents()
                self.assertIs(toast.parentWidget(), main_win)
                bounds = self.module._toast_anchor_bounds(main_win)
                self.assertAlmostEqual(toast.geometry().right(), bounds.right() - 16, delta=2)
                self.assertAlmostEqual(toast.geometry().bottom(), bounds.bottom() - 16, delta=2)
                self.assertFalse(toast.geometry().intersects(child_dlg.geometry()))
            finally:
                toast.close()
                child_dlg.close()
                main_win.close()

    def test_enable_ai_mcp_default_is_disabled(self):
        import TabEx
        self.assertFalse(TabEx.ENABLE_AI_MCP)

    def test_window_drag_grips_and_chrome_blank_areas_start_native_drag(self):
        """工具栏满载时常驻拖动手柄、状态标签及标签栏/书签栏空白处均可拖拽移动窗口。"""
        from PyQt5.QtCore import QEvent, QPoint, QPointF
        from PyQt5.QtGui import QMouseEvent
        from PyQt5.QtWidgets import QWidget
        from tabexplorer import titlebar, tabbar
        win = titlebar._WindowDragGrip(None, show_dots=True)
        self.addCleanup(win.deleteLater)
        with patch('tabexplorer.titlebar.start_native_window_drag', return_value=True) as drag:
            ev = QMouseEvent(QEvent.MouseButtonPress, QPointF(5, 5), Qt.LeftButton, Qt.LeftButton, Qt.NoModifier)
            win.mousePressEvent(ev)
            drag.assert_called_once_with(win)

        lbl = titlebar._DraggableTitleLabel()
        self.addCleanup(lbl.deleteLater)
        with patch('tabexplorer.titlebar.start_native_window_drag', return_value=True) as drag:
            p0 = QPoint(10, 10)
            p1 = QPoint(40, 10)
            lbl.mousePressEvent(QMouseEvent(QEvent.MouseButtonPress, QPointF(5, 5), QPointF(p0), Qt.LeftButton, Qt.LeftButton, Qt.NoModifier))
            lbl.mouseMoveEvent(QMouseEvent(QEvent.MouseMove, QPointF(35, 5), QPointF(p1), Qt.NoButton, Qt.LeftButton, Qt.NoModifier))
            drag.assert_called_once_with(lbl)

        mb = tabbar.CustomMenuBar()
        mb.resize(300, 32)
        self.addCleanup(mb.deleteLater)
        with patch('tabexplorer.tabbar.start_native_window_drag', return_value=True) as drag:
            mb.mousePressEvent(QMouseEvent(QEvent.MouseButtonPress, QPointF(260, 16), QPointF(260, 16), Qt.LeftButton, Qt.LeftButton, Qt.NoModifier))
            mb.mouseMoveEvent(QMouseEvent(QEvent.MouseMove, QPointF(290, 16), QPointF(290, 16), Qt.NoButton, Qt.LeftButton, Qt.NoModifier))
            drag.assert_called_once_with(mb)

        tw = tabbar.DragDropTabWidget()
        bar = tabbar.CustomTabBar(tw)
        bar.owner_tabwidget = tw
        tw.setTabBar(bar)
        tw.addTab(QWidget(), 'a')
        tw.resize(400, 34)
        self.addCleanup(tw.deleteLater)
        with patch('tabexplorer.tabbar.start_native_window_drag', return_value=True) as drag:
            tw.mousePressEvent(QMouseEvent(QEvent.MouseButtonPress, QPointF(350, 16), QPointF(350, 16), Qt.LeftButton, Qt.LeftButton, Qt.NoModifier))
            tw.mouseMoveEvent(QMouseEvent(QEvent.MouseMove, QPointF(385, 16), QPointF(385, 16), Qt.NoButton, Qt.LeftButton, Qt.NoModifier))
            drag.assert_called_once_with(tw)

    def test_new_designer_themes_exist_and_keep_high_contrast_selected_tabs(self):
        from tabexplorer import theme
        saved = theme._current.id
        try:
            for tid in ('alabaster', 'obsidian'):
                self.assertIn(tid, theme.THEME_MODES)
                theme.set_theme(tid)
                self.assertGreaterEqual(
                    theme._contrast(theme.color('tab-selected-fg'), theme.color('tab-selected-bg')), 4.5, tid)
                self.assertNotEqual(theme.color('tab-selected-bg'), theme.color('tab-bar-bg'), tid)
        finally:
            theme.set_theme(saved)

    def test_chrome_active_tab_has_plain_elevated_surface(self):
        """活动标签用纯色背景与非活动标签区分，不叠加顶部色条或光晕。"""
        from PyQt5.QtWidgets import QWidget
        from tabexplorer import tabbar, theme
        saved = theme._current.id
        try:
            for tid in ('dark', 'obsidian', 'light'):
                with self.subTest(theme=tid):
                    theme.set_theme(tid)
                    tw = tabbar.DragDropTabWidget()
                    self.addCleanup(tw.deleteLater)
                    bar = tabbar.CustomTabBar(tw)
                    bar.owner_tabwidget = tw
                    bar.setProperty('chromeSeamlessTabs', True)
                    bar.setExpanding(False)
                    bar.setFixedHeight(34)
                    tw.setTabBar(bar)
                    theme.bind_style(tw, "background: @tab-bar-bg;")
                    theme.bind_style(bar, "QTabBar::tab { background: transparent; color: @tab-inactive-fg; height: 30px; margin: 4px 2px 0 2px; }")
                    tw.addTab(QWidget(), 'inactive')
                    tw.addTab(QWidget(), 'pkgs')
                    tw.setCurrentIndex(1)
                    tw.resize(360, 34)
                    tw.show()
                    self.app.processEvents()
                    pixmap = bar.grab()
                    img = pixmap.toImage()
                    dpr = pixmap.devicePixelRatio()
                    r_in = bar.tabRect(0)
                    r_act = bar.tabRect(1)
                    act_top = img.pixelColor(round(r_act.center().x() * dpr), round((r_act.top() + 5) * dpr))
                    in_top = img.pixelColor(round(r_in.center().x() * dpr), round((r_in.top() + 5) * dpr))
                    self.assertEqual(act_top.name(), theme.qcolor('toolbar-surface-bg').name())
                    self.assertNotEqual(act_top.name(), in_top.name())
                    tw.close()
        finally:
            theme.set_theme(saved)

    def test_redesigned_dialogs_filter_presets_and_swap_sides(self):
        """重构后的书签管理筛选、批量重命名预设、目录比较交换与快速匹配筛选工作正常。"""
        import json
        from tabexplorer.bookmarks import BookmarkManager, BookmarkManagerDialog
        from tabexplorer.batch_rename import BatchRenameDialog
        from tabexplorer.fileops import DirectoryCompareDialog
        from tabexplorer.commands import QuickFindPalette

        with tempfile.TemporaryDirectory() as tmp:
            bm_path = os.path.join(tmp, 'bookmarks.json')
            with open(bm_path, 'w', encoding='utf-8') as fh:
                json.dump({'roots': {'bookmark_bar': {
                    'id': '1', 'name': '书签栏', 'type': 'folder', 'children': []
                }}}, fh)
            bm = BookmarkManager(bm_path)
            bar_id = bm.get_tree()['bookmark_bar']['id']
            bm.add_bookmark(bar_id, 'AlphaDocs', tmp)
            bm.add_bookmark(bar_id, 'BetaLogs', tmp)
            bm_dlg = BookmarkManagerDialog(bm)
            self.addCleanup(bm_dlg.deleteLater)
            bm_dlg.filter_input.setText('Beta')
            visible_names = []
            def _walk(item):
                if not item.isHidden():
                    visible_names.append(item.text(0))
                for i in range(item.childCount()):
                    _walk(item.child(i))
            for i in range(bm_dlg.tree.topLevelItemCount()):
                _walk(bm_dlg.tree.topLevelItem(i))
            self.assertTrue(any('BetaLogs' in n for n in visible_names))
            self.assertFalse(any('AlphaDocs' in n for n in visible_names))
            bm_dlg.close()

            f1 = os.path.join(tmp, 'Hello World.txt')
            with open(f1, 'w', encoding='utf-8') as fh:
                fh.write('x')
            rn = BatchRenameDialog([f1])
            self.addCleanup(rn.deleteLater)
            rn.apply_preset('space_to_underscore')
            self.assertEqual(os.path.basename(rn.rows[0][1]), 'Hello_World.txt')
            rn.apply_preset('lower')
            self.assertEqual(os.path.basename(rn.rows[0][1]), 'hello_world.txt')
            rn.apply_preset('reset')
            self.assertEqual(rn.find_edit.text(), '')
            rn.close()

            cmp_dlg = DirectoryCompareDialog(None, 'C:\\Left', 'D:\\Right')
            self.addCleanup(cmp_dlg.deleteLater)
            cmp_dlg.swap_sides()
            self.assertEqual(cmp_dlg.paths[0].text(), 'D:\\Right')
            self.assertEqual(cmp_dlg.paths[1].text(), 'C:\\Left')
            cmp_dlg.close()

            (Path(tmp) / '配置文件.md').touch()
            preview = Mock()
            qf = QuickFindPalette(None, tmp, preview)
            self.addCleanup(qf.deleteLater)
            qf.setAttribute(Qt.WA_DontShowOnScreen, True)
            qf.show()
            qf.query.setText('alpha')
            qf.query.setText('pzwj')
            self.pump_until(lambda: preview.called)
            preview.assert_called_with('配置文件.md')
            self.assertEqual(qf.results.topLevelItemCount(), 1)
            qf.choose_current()
            self.assertEqual(qf.selected_entry, '配置文件.md')

    def test_breadcrumb_middle_click_alt_d_new_folder_and_swap_split_panes(self):
        """面包屑中键新标签打开、Alt+D 聚焦地址栏、新建文件夹与左右分屏交换工作正常。"""
        from PyQt5.QtCore import QEvent, QPointF
        from PyQt5.QtGui import QMouseEvent
        from PyQt5.QtWidgets import QInputDialog, QStackedWidget, QTabWidget, QWidget
        from tabexplorer import pathbar

        with tempfile.TemporaryDirectory() as tmp:
            sub = os.path.join(tmp, 'child')
            os.makedirs(sub)
            # 1. 新建文件夹 + Alt+D 聚焦地址栏
            pane = types.SimpleNamespace(current_path=tmp, refresh_view=Mock(), select_file_in_explorer=Mock())
            owner = types.SimpleNamespace(
                config={},
                get_active_pane=lambda: pane,
                focus_active_address_bar=Mock(return_value=True),
                duplicate_current_tab=Mock(), close_current_tab=Mock(), reopen_closed_tab=Mock(),
                _cycle_main_tab=Mock(), switch_active_pane=Mock(), swap_split_panes=Mock(),
                create_new_file_in_current_dir=Mock(), create_new_folder_in_current_dir=Mock(),
                _select_tab_by_number=Mock(), show_search_dialog=Mock(), show_command_palette=Mock(),
                show_quick_open=Mock(), show_color_theme_picker=Mock(), quick_find_in_current_directory=Mock(),
                show_frequent_dirs=Mock(), go_back_current_tab=Mock(), go_forward_current_tab=Mock(),
                go_up_current_tab=Mock(), refresh_current_tab=Mock(), add_current_tab_bookmark=Mock(),
                quick_copy_selected_items_for_background_paste=Mock(), quick_paste_to_current_directory=Mock(),
                quick_delete_selected_items=Mock(), swap_selected_filenames=Mock(),
                copy_selection_to_other_pane=Mock(), move_selection_to_other_pane=Mock(),
                undo_last_file_operation=Mock(), calculate_selected_folder_size=Mock(),
                quick_cancel_background_file_operation=Mock(), copy_selected_filename=Mock(),
                toggle_split_view=Mock(), insert_tab_group_marker=Mock(), start_screenshot=Mock(),
                add_new_tab=Mock(),
            )
            with patch.object(QInputDialog, 'getText', return_value=('new_sub', True)), \
                    patch('tabexplorer.mainwindow.show_toast'):
                self.assertTrue(self.module.MainWindow.create_new_folder_in_current_dir(owner))
            self.assertTrue(os.path.isdir(os.path.join(tmp, 'new_sub')))
            self.assertTrue(self.module.MainWindow._run_shortcut(owner, 0x44, False, False, True))
            owner.focus_active_address_bar.assert_called_once()

            # 2. 左右分屏无损交换
            ltw, rtw = QTabWidget(), QTabWidget()
            lcs, rcs = QStackedWidget(), QStackedWidget()
            w_left, w_right = QWidget(), QWidget()
            w_left.current_path, w_right.current_path = tmp, sub
            self.addCleanup(ltw.deleteLater)
            self.addCleanup(rtw.deleteLater)
            self.addCleanup(lcs.deleteLater)
            self.addCleanup(rcs.deleteLater)
            lcs.addWidget(w_left)
            ltw.addTab(QWidget(), 'left')
            rcs.addWidget(w_right)
            rtw.addTab(QWidget(), 'right')
            split_owner = types.SimpleNamespace(
                _split_active=True, tab_widget=ltw, content_stack=lcs,
                split_tab_widget=rtw, split_content_stack=rcs,
                get_active_pane=lambda: w_left, _get_split_pane=lambda: w_right,
                _apply_tab_grouping_for_pane=Mock(), set_active_pane_to_group=Mock(),
                update_navigation_buttons=Mock(), _refresh_context_actions=Mock(),
                save_pinned_tabs=Mock(), _schedule_session_snapshot=Mock(),
            )
            self.assertTrue(self.module.MainWindow.swap_split_panes(split_owner))
            self.assertIs(lcs.widget(0), w_right)
            self.assertIs(rcs.widget(0), w_left)
            self.assertEqual(ltw.tabText(0), 'right')
            self.assertEqual(rtw.tabText(0), 'left')

            # 3. 面包屑中键新标签打开
            host = QWidget()
            host.add_new_tab = Mock()
            self.addCleanup(host.deleteLater)
            bar = pathbar.SimplePathBar(host)
            self.addCleanup(bar.deleteLater)
            bar.set_path(sub)
            bar.resize(480, 30)
            bar.grab()
            seg = next(r for r in bar._display_regions if r['kind'] == 'segment' and r['payload'])
            cx = (seg['x0'] + seg['x1']) / 2.0
            ev = QMouseEvent(QEvent.MouseButtonPress, QPointF(cx, 15.0),
                             Qt.MiddleButton, Qt.MiddleButton, Qt.NoModifier)
            bar.mousePressEvent(ev)
            host.add_new_tab.assert_called_once_with(seg['payload'], is_shell=False)
            bar.close()

    def test_tab_context_menu_and_show_about_construct_cleanly(self):
        """标签右键菜单与关于对话框无未定义符号，且菜单项完整渲染。"""
        from PyQt5.QtWidgets import QDialog, QStackedWidget, QTabWidget, QWidget
        with tempfile.TemporaryDirectory() as tmp:
            host = QWidget()
            self.addCleanup(host.deleteLater)
            tw = QTabWidget(host)
            cs = QStackedWidget(host)
            pane = QWidget(host)
            pane.current_path = tmp
            pane.is_pinned = False
            pane.tab_group_collapsed = False
            pane.set_auto_refresh_frozen = Mock()
            pane.is_auto_refresh_frozen = lambda: False
            cs.addWidget(pane)
            tw.addTab(QWidget(), 'work')
            tw.resize(300, 34)
            host.show()
            self.app.processEvents()

            host._resolve_group = lambda _target=None: (tw, cs, False)
            host._tab_group_range = lambda _tw, _idx: (0, 0)
            host._closable_tabs = lambda _tw, _tab, right_only=False: []
            host.runtime_information = lambda: 'TabEx test runtime info'

            captured = []
            with patch('tabexplorer.mainwindow.exec_menu',
                       side_effect=lambda menu, _pos: captured.append([(a.text(), a.icon().isNull())
                                                                       for a in menu.actions() if not a.isSeparator()])):
                pos = tw.tabBar().tabRect(0).center()
                self.module.MainWindow.tab_context_menu(host, pos, tw)
            self.assertEqual(len(captured), 1)
            texts = [text for text, _no_icon in captured[0]]
            # 分组和关闭类菜单项也要有图标，与上方各项对齐
            self.assertEqual([text for text, no_icon in captured[0] if no_icon], [])
            for expected in ('固定标签', '添加书签', '冻结自动刷新', '复制路径', '复制文件夹名', '在此处打开终端', '关闭该分组'):
                self.assertIn(expected, texts)

            with patch.object(QDialog, 'exec_', return_value=QDialog.Accepted):
                self.module.MainWindow.show_about(host)
            host.close()


if __name__ == '__main__':
    unittest.main()
