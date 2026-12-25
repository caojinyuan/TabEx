"""TabEx 回归测试：搜索生命周期、搜索/文件操作功能边界及完整主程序集成。

阅读方法：每个 test_ 开头的方法就是一个测试用例，下面的中文说明描述场景和预期。
assertEqual / assertTrue / assertFalse：检查实际结果是否等于预期、是否为真或为假。
assertRaises：检查危险或无效操作是否按预期报错；这里报错反而表示保护生效。
patch / SimpleNamespace：用可控的模拟对象代替外部服务或界面对象，不代表真实环境测试。
TemporaryDirectory：在临时目录中准备文件，退出后自动清理，不使用用户的工作文件。
setUp：每个用例执行前准备环境；setUpClass：同一组用例共用的环境只准备一次。

运行：python -m unittest discover -s tests -p "test_regressions_search.py" -v
覆盖边界：包含真实临时文件和 Qt 窗口测试，但不覆盖真实网络盘、Everything 服务、
系统回收站、完整 Explorer 交互及长时间性能压测；截图生成不等于自动验证视觉正确性。
"""

from collections import OrderedDict
from contextlib import nullcontext
import hashlib
import os
from pathlib import Path
import queue
import tempfile
import threading
import time
import types
import unittest
from unittest.mock import Mock, patch
from PyQt5.QtCore import QTimer
from PyQt5.QtWidgets import QApplication

from regression_support import ROOT, app, patch_all, load_definitions


class SearchLifecycleTests(unittest.TestCase):
    """第一组：搜索任务的结束、取消、结果隔离和缓存，共 5 个用例。"""

    def setUp(self):
        self.search = types.SimpleNamespace(do_search=lambda task, *args: None)
        self.namespace = load_definitions(
            {'_SearchCancelled', '_SearchResultQueue', '_SearchTask'},
            queue=queue, threading=threading, os=os, tr=lambda value: value,
            SEARCH_RESULT_QUEUE_MAXSIZE=2, SearchDialog=self.search)

    def task(self):
        return self.namespace['_SearchTask'](str(ROOT), '', 100)

    def test_finished_even_when_engine_returns_early(self):
        """搜索引擎提前返回后，任务仍正确结束。

        场景：用立即返回的模拟搜索引擎执行一次搜索。
        预期：搜索状态变为已结束，结果队列收到 finished 完成通知。
        """
        task = self.task()
        task.run()
        self.assertFalse(task.is_searching)
        self.assertEqual(task.result_queue.get_nowait(), {'type': 'finished'})

    def test_cancelled_task_cannot_write_into_next_task(self):
        """取消旧搜索后，旧结果不能污染新任务。

        场景：创建两个独立任务，取消旧任务后尝试向它写入结果。
        预期：旧任务写入被拒绝，新任务仍处于搜索状态且队列为空。
        """
        previous = self.task()
        current = self.task()
        previous.cancel_event.set()
        with self.assertRaises(self.namespace['_SearchCancelled']):
            previous.add_search_results_batch([{'path': 'old'}])
        self.assertTrue(current.is_searching)
        self.assertTrue(current.result_queue.empty())

    def test_cancel_releases_full_queue_producer(self):
        """队列已满且任务已取消时，写入会退出而不是继续等待。

        场景：填满容量为 2 的队列，先取消任务，再尝试写入第三条消息。
        预期：立即抛出取消异常；本用例不模拟已阻塞的生产线程被唤醒。
        """
        task = self.task()
        task.result_queue.put({})
        task.result_queue.put({})
        task.cancel_event.set()
        with self.assertRaises(self.namespace['_SearchCancelled']):
            task.result_queue.put({})

    def test_invalid_path_reports_error_and_finishes(self):
        """搜索目录无效时，报告错误并发送完成通知。

        场景：模拟 isdir 返回 False，表示目标不是有效目录。
        预期：先收到状态消息，再收到 finished；不访问真实离线目录。
        """
        task = self.task()
        with patch.object(os.path, 'isdir', return_value=False):
            task.run()
        self.assertEqual(task.result_queue.get_nowait()['type'], 'status')
        self.assertEqual(task.result_queue.get_nowait()['type'], 'finished')

    def test_cache_updates_expires_and_separates_engines(self):
        """缓存可更新、会过期，且不同搜索引擎不会共用缓存键。

        场景：同一个键先写旧值再写新值，将时间戳回拨 6 秒模拟过期。
        预期：更新后读到新值，过期后读不到值；Everything 与普通搜索的键不同。
        """
        namespace = load_definitions({'SearchCache'}, OrderedDict=OrderedDict,
                                     threading=threading, time=time, hashlib=hashlib)
        cache = namespace['SearchCache'](max_size=2)
        cache.put('key', ['old'])
        cache.put('key', ['new'])
        self.assertEqual(cache.get('key'), ['new'])
        cache._timestamps['key'] -= 6
        self.assertIsNone(cache.get('key'))
        self.assertNotEqual(cache.get_key('root', 'text', True, False, '', use_everything=True),
                            cache.get_key('root', 'text', True, False, '', use_everything=False))


class IntegrationTests(unittest.TestCase):
    """第五组：导入完整主程序，验证搜索、工作区及 Qt 对话框配合，共 9 个用例。"""

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.module = app

    def pump_until(self, predicate):
        """持续处理 Qt 界面事件，等待指定条件成立；超过 5 秒仍未成立则测试失败。"""
        deadline = time.monotonic() + 5
        while not predicate() and time.monotonic() < deadline:
            self.app.processEvents()
        self.assertTrue(predicate())

    def test_real_search_finishes_and_restores_buttons(self):
        """普通文件名搜索完成后，结果与按钮状态正确。

        场景：临时目录放入 needle.txt，在真实搜索窗口搜索 needle，关闭内容搜索。
        预期：显示一个结果，搜索按钮可用，停止按钮不可用；禁用 Everything 走本地搜索。
        """
        with tempfile.TemporaryDirectory() as directory:
            (Path(directory) / 'needle.txt').write_text('content', encoding='utf-8')
            with patch_all('detect_everything', return_value=None):
                dialog = self.module.SearchDialog(directory)
            dialog.file_type_input.setText('txt')
            dialog.search_content_cb.setChecked(False)
            dialog.search_input.setEditText('needle')
            dialog.start_search()
            self.pump_until(lambda: not dialog.is_searching)
            self.assertEqual(dialog.result_model.rowCount(), 1)
            self.assertTrue(dialog.search_btn.isEnabled())
            self.assertFalse(dialog.stop_btn.isEnabled())
            dialog.close()

    def test_everything_early_return_restores_ui(self):
        """Everything 返回结果后，界面退出搜索状态并恢复排序。

        场景：真实搜索窗口使用模拟的 Everything 结果，返回一个临时文件路径。
        预期：显示一个结果，搜索按钮可用，停止按钮不可用，排序开启。
        模拟范围：不启动真实 es.exe 或 Everything 服务。
        """
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / 'needle.txt'
            path.write_text('content', encoding='utf-8')
            with patch_all('detect_everything', return_value='fake-es.exe'):
                dialog = self.module.SearchDialog(directory)
            dialog.search_input.setEditText('needle')
            with patch.object(self.module._SearchTask, 'search_with_everything', return_value=[str(path)]):
                dialog.start_search()
                self.pump_until(lambda: not dialog.is_searching)
            self.assertEqual(dialog.result_model.rowCount(), 1)
            self.assertTrue(dialog.search_btn.isEnabled())
            self.assertFalse(dialog.stop_btn.isEnabled())
            self.assertTrue(dialog.result_list.isSortingEnabled())
            dialog.close()

    def test_stop_then_restart_ignores_old_results(self):
        """停止搜索后立即重搜，只显示新任务的结果。

        场景：先搜索 old，立即停止，再搜索临时目录中实际存在的 new.txt。
        预期：旧任务取消标志已设置，最终只有 new.txt 一条结果。
        """
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / 'new.txt'
            source.write_text('new', encoding='utf-8')
            with patch_all('detect_everything', return_value=None):
                dialog = self.module.SearchDialog(directory)
            dialog.search_content_cb.setChecked(False)
            dialog.file_type_input.setText('txt')
            dialog.search_input.setEditText('old')
            dialog.start_search()
            previous = dialog._search_task
            dialog.stop_search()
            dialog.search_input.setEditText('new')
            dialog.start_search()
            self.pump_until(lambda: not dialog.is_searching)
            self.assertTrue(previous.cancel_event.is_set())
            rows = dialog.result_model.snapshot_rows()
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0]['path'], str(source))
            dialog.close()

    def test_everything_failure_is_visible_and_finishes(self):
        """Everything 启动失败时，显示错误且允许再次搜索。

        场景：模拟启动子进程时抛出 ES unavailable 错误。
        预期：搜索结束，状态栏包含错误原因，搜索按钮重新可用。
        """
        with tempfile.TemporaryDirectory() as directory:
            with patch_all('detect_everything', return_value='missing-es.exe'):
                dialog = self.module.SearchDialog(directory)
            dialog.use_everything_cb.setChecked(True)
            with patch.object(self.module.subprocess, 'Popen', side_effect=OSError('ES unavailable')):
                dialog.start_search()
                self.pump_until(lambda: not dialog.is_searching)
            self.assertIn('ES unavailable', dialog.status_label.text())
            self.assertTrue(dialog.search_btn.isEnabled())
            dialog.close()

    def test_workspace_preserves_duplicates_groups_and_active_index(self):
        """保存工作区快照时，保留重复标签、固定状态和分组信息。

        场景：模拟左侧两个同路径标签，其中一个固定、另一个有颜色，右侧一个标签。
        预期：快照包含两组，左侧两个标签均保留，选中索引、固定标记和颜色正确。
        模拟范围：使用内存对象代表标签，不创建 Explorer，也不写配置文件。
        """
        tabs = [types.SimpleNamespace(current_path=r'C:\same', is_pinned=False, bookmark_group_color='red'),
                types.SimpleNamespace(current_path=r'C:\same', is_pinned=True),
                types.SimpleNamespace(current_path=r'D:\right', tab_group_separator_name='group')]
        left = types.SimpleNamespace(count=lambda: 2, widget=lambda index: tabs[index])
        right = types.SimpleNamespace(count=lambda: 1, widget=lambda index: tabs[2])
        owner = types.SimpleNamespace(_all_groups=lambda: [
            (types.SimpleNamespace(currentIndex=lambda: 1), left),
            (types.SimpleNamespace(currentIndex=lambda: 0), right)])
        result = self.module.MainWindow._capture_named_workspace(owner)
        self.assertEqual(len(result['groups']), 2)
        self.assertEqual(len(result['groups'][0]['tabs']), 2)
        self.assertEqual(result['groups'][0]['active_index'], 1)
        self.assertTrue(result['groups'][0]['tabs'][1]['is_pinned'])
        self.assertEqual(result['groups'][0]['tabs'][0]['bookmark_group_color'], 'red')

    def test_workspace_open_appends_and_restores_each_group(self):
        """打开工作区时追加标签，保留当前内容并恢复分屏。

        场景：模拟当前已有 existing 标签，再打开含两个左侧标签和一个右侧标签的工作区。
        预期：existing 不丢失，新标签按顺序追加，固定标记、左侧选中位置及分屏状态正确。
        模拟范围：标签创建、分屏和配置保存均用内存对象代替。
        """
        left = types.SimpleNamespace(items=[types.SimpleNamespace(current_path='existing')], selected=0)
        right = types.SimpleNamespace(items=[], selected=0)
        for group in (left, right):
            group.widget = lambda index, current=group: current.items[index]
            group.setCurrentIndex = lambda index, current=group: setattr(current, 'selected', index)
        state = {'groups': [
            {'tabs': [{'path': 'left-one', 'is_pinned': True}, {'path': 'left-two', 'bookmark_group_color': 'red'}], 'active_index': 1},
            {'tabs': [{'path': 'right-one'}], 'active_index': 0}]}
        owner = types.SimpleNamespace(
            config={'named_workspaces': {'test': state}}, _choose_named_workspace=lambda: 'test',
            _batch_tab_restore=nullcontext,
            _split_active=False, tab_widget=left, split_tab_widget=right,
            _content_stack_for=lambda target: target,
            _apply_tab_grouping_for_pane=lambda target: None,
            save_pinned_tabs=lambda: None, _schedule_session_snapshot=lambda: None)
        owner._activate_split_layout = lambda: setattr(owner, '_split_active', True)

        def add_tab(path, target_tabwidget, **kwargs):
            tab = types.SimpleNamespace(current_path=path, update_tab_title=lambda: None, **kwargs)
            target_tabwidget.items.append(tab)
            return len(target_tabwidget.items) - 1

        owner.add_new_tab = add_tab
        owner._append_workspace_groups = types.MethodType(self.module.MainWindow._append_workspace_groups, owner)
        self.module.MainWindow.open_named_workspace(owner)
        self.assertEqual([tab.current_path for tab in left.items], ['existing', 'left-one', 'left-two'])
        self.assertTrue(left.items[1].is_pinned)
        self.assertEqual(left.selected, 2)
        self.assertEqual(right.items[0].current_path, 'right-one')
        self.assertTrue(owner._split_active)

    def test_workspace_manager_separates_open_and_switch(self):
        """管理器中的打开保留当前操作，切换调用替换式恢复。"""
        owner = types.SimpleNamespace(
            config={'named_workspaces': {'demo': {'groups': []}}},
            open_named_workspace=Mock(),
            switch_named_workspace=Mock(),
        )
        dialog = self.module.WorkspaceManagerDialog(owner)
        with patch.object(dialog, '_preview_restore', return_value={'groups': []}):
            dialog.open_selected()
        owner.open_named_workspace.assert_called_once_with('demo', state={'groups': []})
        owner.switch_named_workspace.assert_not_called()
        dialog.close()

        dialog = self.module.WorkspaceManagerDialog(owner)
        with patch.object(dialog, '_preview_restore', return_value={'groups': []}):
            dialog.switch_selected()
        owner.switch_named_workspace.assert_called_once_with('demo', state={'groups': []})
        dialog.close()

    def test_invalid_workspace_does_not_replace_current_tabs(self):
        """无标签或损坏的工作区不能先清掉当前布局。"""
        owner = types.SimpleNamespace(
            config={'named_workspaces': {'target': {'groups': [{'tabs': []}]}}},
            _replace_workspace=Mock(),
        )
        with patch_all('show_toast') as warning:
            self.assertFalse(self.module.MainWindow.switch_named_workspace(owner, 'target'))
        owner._replace_workspace.assert_not_called()
        warning.assert_called_once()

    def test_clear_tabs_for_workspace_switch_releases_both_widgets(self):
        """清理切换前的标签时关闭 Explorer 内容并释放占位页。"""
        class Content:
            def __init__(self):
                self.cleanup_called = False
                self.refresh_active = True
                self.deleted = False

            def cleanup(self):
                self.cleanup_called = True

            def set_refresh_active(self, active):
                self.refresh_active = active

            def deleteLater(self):
                self.deleted = True

        class Placeholder:
            def __init__(self):
                self.deleted = False

            def deleteLater(self):
                self.deleted = True

        content, placeholder = Content(), Placeholder()

        class Stack:
            def __init__(self, value):
                self.items = [value]

            def count(self):
                return len(self.items)

            def widget(self, index):
                return self.items[index]

            def removeWidget(self, value):
                self.items.remove(value)

        class Tabs:
            def __init__(self, value):
                self.items = [value]

            def count(self):
                return len(self.items)

            def widget(self, index):
                return self.items[index]

            def removeTab(self, index):
                self.items.pop(index)

        stack, tabs = Stack(content), Tabs(placeholder)
        owner = types.SimpleNamespace(
            _all_groups=lambda: [(tabs, stack)],
            _split_active=False,
            _active_pane=content,
            update_navigation_buttons=Mock(),
        )
        self.module.MainWindow._clear_tabs_for_workspace_switch(owner)
        self.assertTrue(content.cleanup_called)
        self.assertFalse(content.refresh_active)
        self.assertTrue(content.deleted)
        self.assertTrue(placeholder.deleted)
        self.assertEqual(stack.count(), 0)
        self.assertEqual(tabs.count(), 0)

    def test_workspace_manager_shows_nested_groups_and_tabs(self):
        """工作区管理器按工作区、分组和标签展示快照内容。

        场景：提供带分组标签、未分组标签及右侧分屏标签的工作区，还有旧格式记录。
        预期：工作区为根节点，分组下显示其标签，保存时间及旧记录兼容显示正确。
        """
        owner = types.SimpleNamespace(config={'named_workspaces': {
            'Zulu': {'saved_at': 123.0},
            'Alpha': {'groups': [
                {'tabs': [
                    {'path': r'C:\one', 'bookmark_group_color': 'red', 'tab_group_name': 'Project'},
                    {'path': r'C:\two', 'bookmark_group_color': 'red'},
                    {'path': r'C:\three'},
                ]},
                {'tabs': [{'path': r'D:\right'}]},
            ]},
        }})
        dialog = self.module.WorkspaceManagerDialog(owner)
        self.assertEqual(dialog.tree.topLevelItemCount(), 2)
        self.assertEqual(dialog.tree.topLevelItem(0).text(0), 'Alpha')
        self.assertEqual(dialog.tree.topLevelItem(0).text(1), '未知')
        self.assertEqual(dialog.tree.topLevelItem(0).childCount(), 3)
        group_item = dialog.tree.topLevelItem(0).child(0)
        self.assertIn('Project (2)', group_item.text(0))
        self.assertEqual(group_item.childCount(), 2)
        self.assertIn(r'C:\two', group_item.child(1).text(0))
        self.assertIn(r'D:\right', dialog.tree.topLevelItem(0).child(2).text(0))
        self.assertEqual(
            dialog.tree.topLevelItem(1).text(1),
            time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(123.0)))
        self.assertEqual(dialog.tree.headerItem().text(1), '保存时间')
        dialog.close()

    def test_workspace_manager_can_remove_tab_and_ungroup(self):
        """工作区管理器可删除单个标签并取消分组而保留其他标签。

        场景：分组含两个标签，另有一个未分组标签且当前选中最后一个。
        预期：删除标签后活动索引调整，取消分组只清除分组元数据。
        """
        state = {'saved_at': 1.0, 'groups': [{'tabs': [
            {'path': 'one', 'bookmark_group_color': 'red', 'tab_group_name': 'Group'},
            {'path': 'two', 'bookmark_group_color': 'red', 'tab_group_name': 'Group'},
            {'path': 'three'},
        ], 'active_index': 2}]}
        owner = types.SimpleNamespace(
            config={'named_workspaces': {'demo': state}},
            save_config=Mock(),
        )
        dialog = self.module.WorkspaceManagerDialog(owner)
        root = dialog.tree.topLevelItem(0)
        group_item = root.child(0)
        from PyQt5.QtWidgets import QMessageBox
        with patch.object(QMessageBox, 'question', return_value=QMessageBox.Yes):
            dialog.tree.setCurrentItem(group_item.child(1))
            dialog.delete_selected()
        pane = state['groups'][0]
        self.assertEqual([entry['path'] for entry in pane['tabs']], ['one', 'three'])
        self.assertEqual(pane['active_index'], 1)

        dialog.tree.setCurrentItem(dialog.tree.topLevelItem(0).child(0))
        dialog.ungroup_selected()
        self.assertEqual(state['groups'][0]['tabs'][0]['bookmark_group_color'], '')
        self.assertEqual(state['groups'][0]['tabs'][0]['tab_group_name'], '')
        owner.save_config.assert_called_with(immediate=True)
        dialog.close()

    def test_workspace_manager_can_delete_a_group(self):
        """删除分组会移除该分组的全部标签并修正活动索引。"""
        state = {'groups': [{'tabs': [
            {'path': 'one', 'bookmark_group_color': 'red'},
            {'path': 'two', 'bookmark_group_color': 'red'},
            {'path': 'three'},
        ], 'active_index': 1}]}
        owner = types.SimpleNamespace(
            config={'named_workspaces': {'demo': state}},
            save_config=Mock(),
        )
        dialog = self.module.WorkspaceManagerDialog(owner)
        dialog.tree.setCurrentItem(dialog.tree.topLevelItem(0).child(0))
        from PyQt5.QtWidgets import QMessageBox
        with patch.object(QMessageBox, 'question', return_value=QMessageBox.Yes):
            dialog.delete_selected()
        self.assertEqual([entry['path'] for entry in state['groups'][0]['tabs']], ['three'])
        self.assertEqual(state['groups'][0]['active_index'], 0)
        dialog.close()

    def test_saving_named_workspace_records_saved_time(self):
        """保存或覆盖工作区时记录当前时间。

        场景：以固定时钟保存一个命名工作区。
        预期：快照内容保留，并附上可用于列表显示的保存时间。
        """
        owner = types.SimpleNamespace(
            config={},
            _capture_named_workspace=lambda: {'version': 1, 'groups': []},
            save_config=Mock(),
        )
        with patch.object(self.module.QInputDialog, 'getText', return_value=('demo', True)), \
                patch.object(self.module.time, 'time', return_value=123.0), \
                patch_all('show_toast'):
            self.module.MainWindow.save_named_workspace(owner)
        self.assertEqual(owner.config['named_workspaces']['demo']['saved_at'], 123.0)
        self.assertEqual(owner.config['named_workspaces']['demo']['groups'], [])
        owner.save_config.assert_called_once_with(immediate=True)

    def test_slow_tab_activation_does_not_stat_or_scan(self):
        """激活慢路径标签时，不同步调用目录存在性检查。

        场景：模拟离线共享路径，并让任何 os.path.isdir 调用立即导致测试失败。
        预期：激活顺利完成，标签被标记为活动状态，没有调用 isdir。
        模拟范围：不连接真实网络盘，也不测响应时间或拦截所有文件系统接口。
        """
        tab = types.SimpleNamespace(current_path=r'\\offline\share', _is_slow_path=lambda path: True,
                                    _consume_pending_refresh=lambda **kwargs: None,
                                    _start_keepalive_sync=lambda: None)
        with patch.object(os.path, 'isdir', side_effect=AssertionError('UI filesystem call')):
            self.module.FileExplorerTab.set_refresh_active(tab, True)
        self.assertTrue(tab._refresh_active)

    def test_new_dialogs_construct_and_compare(self):
        """目录比较窗口能完成比较并生成非空截图。

        场景：创建真实 Qt 比较窗口，左侧临时目录有一个文件，右侧为空。
        预期：比较结束后显示一条差异，窗口截图对象非空，并保存到系统临时目录。
        边界：截图留作人工检查，此用例不自动判断布局或像素内容是否正确。
        """
        with tempfile.TemporaryDirectory() as directory:
            left, right = Path(directory) / 'left', Path(directory) / 'right'
            left.mkdir()
            right.mkdir()
            (left / 'only').write_text('left', encoding='utf-8')
            dialog = self.module.DirectoryCompareDialog(None, str(left), str(right))
            dialog.start_compare()
            self.pump_until(lambda: not dialog.running)
            self.assertEqual(dialog.table.topLevelItemCount(), 1)
            dialog.show()
            self.app.processEvents()
            self.assertFalse(dialog.grab().isNull())
            dialog.grab().save(os.path.join(tempfile.gettempdir(), 'TabEx-compare-check.png'))
            dialog.close()

    def test_preview_cancel_and_dialog_render(self):
        """差异预览显示变更文本，取消后不批准操作。

        场景：打开真实 Qt 预览窗口，展示 old 到 new 的变化，再自动执行取消。
        预期：预览包含删除行 -old，保存界面截图，确认函数返回 False。
        边界：本用例只验证预览与取消，不执行文件写入。
        """
        from PyQt5.QtWidgets import QPlainTextEdit

        def cancel_preview():
            dialog = self.app.activeModalWidget()
            self.assertIsNotNone(dialog)
            self.assertIn('-old', dialog.findChild(QPlainTextEdit).toPlainText())
            dialog.grab().save(os.path.join(tempfile.gettempdir(), 'TabEx-preview-check.png'))
            dialog.reject()

        QTimer.singleShot(50, cancel_preview)
        result = self.module._confirm_file_preview(None, 'Preview', 'sample.txt', 'old\n', 'new\n')
        self.assertFalse(result)


class FunctionalBoundaryTests(unittest.TestCase):
    """功能边界：真实临时文件配合可控错误，检查搜索和文件操作的分支。"""

    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.module = app

    def search_rows(self, directory, keyword, filename=True, content=False, **options):
        """运行普通搜索的实际实现并收集结果；小数据集不会填满结果队列。"""
        task = self.module._SearchTask(directory, '', options.pop('limit', 100), options.pop('ripgrep_path', None))
        self.module.SearchDialog.do_search(task, keyword, filename, content, **options)
        rows = []
        while not task.result_queue.empty():
            message = task.result_queue.get_nowait()
            if message['type'] == 'result_batch':
                rows.extend(message['items'])
        return rows

    def test_filename_case_word_and_extension_filters(self):
        """搜索大小写、整词和扩展名过滤可组合，排除大小写不同及部分词命中。"""
        with tempfile.TemporaryDirectory() as directory:
            for name in ('Needle.txt', 'needle.txt', 'Needles.txt', 'Needle.log'):
                (Path(directory) / name).write_bytes(b'')
            rows = self.search_rows(directory, 'Needle', file_types='txt',
                                    match_case=True, match_whole_word=True)
            self.assertEqual({Path(row['path']).name for row in rows}, {'Needle.txt'})

    def test_content_search_ascii_and_chinese_encodings(self):
        """内容搜索识别 ASCII 整词、UTF-8 中文和 GBK 中文，不把文件名当内容。"""
        with tempfile.TemporaryDirectory() as directory:
            contents = {'ascii.txt': b'Alpha alphabet', 'utf8.txt': '测试文字'.encode('utf-8'),
                        'gbk.txt': '测试文字'.encode('gbk'), 'Alpha.txt': b'unrelated'}
            for name, content in contents.items():
                (Path(directory) / name).write_bytes(content)
            for keyword, options, expected in (
                    ('Alpha', {'match_case': True, 'match_whole_word': True}, {'ascii.txt'}),
                    ('测试', {}, {'utf8.txt', 'gbk.txt'}),
                    ('absent', {}, set())):
                with self.subTest(keyword=keyword):
                    rows = self.search_rows(directory, keyword, False, True, file_types='txt', **options)
                    self.assertEqual({Path(row['path']).name for row in rows}, expected)

    def test_ripgrep_content_search_matches_python_scan(self):
        """内置 ripgrep 的内容搜索与 Python 扫描结果一致：大小写、整词、扩展名、UTF-8/GBK 中文、二进制扩展名。"""
        ripgrep = self.module.detect_ripgrep()
        if not ripgrep:
            self.skipTest('rg.exe not available')
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            (root / 'sub').mkdir()
            contents = {'ascii.txt': b'Alpha alphabet', 'sub/nested.txt': b'ALPHA', 'utf8.txt': '测试文字'.encode('utf-8'),
                        'gbk.txt': '测试文字'.encode('gbk'), 'data.exe': b'Alpha', 'other.log': b'Alpha',
                        'Alpha.txt': b'unrelated', '-dash.txt': b'a -x b'}
            for name, content in contents.items():
                (root / name).write_bytes(content)
            cases = (
                ('Alpha', {'match_case': True, 'match_whole_word': True}),
                ('alpha', {}),
                ('alpha', {'match_whole_word': True, 'file_types': '*.txt'}),
                ('测试', {}),
                ('-x', {}),
                ('absent', {}),
            )
            for keyword, options in cases:
                with self.subTest(keyword=keyword, options=options):
                    expected = {row['path'] for row in self.search_rows(directory, keyword, False, True, **options)}
                    actual = {row['path'] for row in self.search_rows(
                        directory, keyword, False, True, ripgrep_path=ripgrep, **options)}
                    self.assertEqual(actual, expected)

    def test_ripgrep_failure_falls_back_to_python_scan(self):
        """ripgrep 无法启动时自动回退到 Python 扫描，搜索结果不丢失。"""
        with tempfile.TemporaryDirectory() as directory:
            (Path(directory) / 'hit.txt').write_bytes(b'needle')
            rows = self.search_rows(directory, 'needle', False, True,
                                    ripgrep_path=str(Path(directory) / 'missing-rg.exe'))
            self.assertEqual({Path(row['path']).name for row in rows}, {'hit.txt'})

    def test_content_search_skips_known_binary_files(self):
        """二进制扩展名内即使包含关键字，也不会被当作文本内容搜索结果。"""
        with tempfile.TemporaryDirectory() as directory:
            (Path(directory) / 'data.exe').write_bytes(b'needle')
            (Path(directory) / 'data.txt').write_bytes(b'needle')
            rows = self.search_rows(directory, 'needle', False, True)
            self.assertEqual({Path(row['path']).name for row in rows}, {'data.txt'})

    def test_search_result_limit_and_cache_storage(self):
        """普通搜索遵守结果上限，完整的小结果集保存到缓存；界面复用另有流程测试。"""
        with tempfile.TemporaryDirectory() as directory:
            for index in range(30):
                (Path(directory) / f'needle-{index}.txt').write_bytes(b'text')
            self.assertEqual(len(self.search_rows(directory, 'needle', limit=7)), 7)
            cache = self.module.SearchCache()
            with patch_all('_search_cache', cache):
                rows = self.search_rows(directory, 'needle', cache_key='test-key')
                self.assertEqual(len(rows), 30)
                self.assertEqual(cache.get('test-key'), rows)

    def test_everything_arguments_filter_and_result_limit(self):
        """Everything 参数保留目录范围及多个扩展名，结果再做名称过滤并限制数量。

        模拟子进程输出，不启动真实 Everything，也不对索引中的每个路径执行 exists。
        """
        task = self.module._SearchTask(r'C:\scope', 'fake-es.exe', 2)
        process = Mock(returncode=0)
        process.communicate.return_value = ('C:\\scope\\Needle.c\nC:\\scope\\other.h\n'
                                            'C:\\scope\\Needle.h\nC:\\scope\\Needle-more.c', '')
        process.poll.return_value = 0
        with patch.object(self.module.subprocess, 'Popen', return_value=process) as launch, \
                patch.object(os.path, 'exists', side_effect=AssertionError('逐条访问磁盘')):
            results = task.search_with_everything('Needle', task.search_path, '*.c,*.h', True, True)
        self.assertEqual(results, [r'C:\scope\Needle.c', r'C:\scope\Needle.h'])
        self.assertEqual(launch.call_args.args[0],
                         ['fake-es.exe', '-max-results', '2', '-path', 'C:\\scope', 'Needle', 'ext:c;h'])
        process.kill.assert_not_called()

    def test_everything_cancel_kills_and_reaps_process(self):
        """取消 Everything 搜索后终止并回收仍在运行的子进程，返回空结果。"""
        task = self.module._SearchTask('unused', 'fake-es.exe', 10)
        task.cancel_event.set()
        process = Mock()
        process.poll.return_value = None
        with patch.object(self.module.subprocess, 'Popen', return_value=process):
            self.assertEqual(task.search_with_everything('test', ''), [])
        process.kill.assert_called_once_with()
        process.communicate.assert_called_once_with()

    def test_everything_timeout_and_nonzero_exit_surface_errors(self):
        """Everything 超时与非零退出均上报错误，超时会清理子进程。

        用可控时钟直接越过截止时间，不实际等待 30 秒。
        """
        task = self.module._SearchTask('unused', 'fake-es.exe', 10)
        process = Mock(returncode=1)
        process.poll.return_value = None
        with patch.object(self.module.subprocess, 'Popen', return_value=process), \
                patch.object(self.module.time, 'monotonic', side_effect=[100, 131]):
            with self.assertRaises(RuntimeError):
                task.search_with_everything('test', '')
        process.kill.assert_called_once_with()
        process.poll.return_value = 1
        process.communicate.return_value = ('', 'index unavailable')
        with patch.object(self.module.subprocess, 'Popen', return_value=process):
            with self.assertRaisesRegex(RuntimeError, 'index unavailable'):
                task.search_with_everything('test', '')

    def test_copy_duplicate_names_keep_every_version(self):
        """反复复制同名文件时自动递增副本名，三个版本的字节内容都保留。"""
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / 'report.txt'
            destination = Path(directory) / 'destination'
            destination.mkdir()
            for value in (b'first', b'second', b'third'):
                source.write_bytes(value)
                worker = self.module.FileBatchOpWorker('copy', [str(source)], str(destination))
                worker.run()
                self.assertEqual(worker.ok_count, 1)
            self.assertEqual({path.name: path.read_bytes() for path in destination.iterdir()},
                             {'report.txt': b'first', 'report - copy.txt': b'second',
                              'report - copy2.txt': b'third'})

    def test_file_batch_continues_after_missing_source(self):
        """批量复制中一个源文件丢失时，记录失败项并继续复制其余有效文件。"""
        with tempfile.TemporaryDirectory() as directory:
            good = Path(directory) / 'good'
            missing = Path(directory) / 'missing'
            good.write_bytes(b'ok')
            destination = Path(directory) / 'destination'
            destination.mkdir()
            worker = self.module.FileBatchOpWorker('copy', [str(missing), str(good)], str(destination))
            worker.run()
            self.assertEqual((worker.ok_count, worker.fail_count), (1, 1))
            self.assertEqual(worker.failed_paths, [str(missing)])
            self.assertEqual((destination / 'good').read_bytes(), b'ok')

    def test_permanent_delete_nested_tree_preserves_neighbor(self):
        """显式永久删除仅移除选中的嵌套目录，旁边未选中的文件仍然存在。

        所有内容均在临时目录内，不删除用户文件或使用系统回收站。
        """
        with tempfile.TemporaryDirectory() as directory:
            selected = Path(directory) / 'selected'
            (selected / 'child' / 'empty').mkdir(parents=True)
            (selected / 'child' / 'file').write_bytes(b'delete')
            neighbor = Path(directory) / 'keep'
            neighbor.write_bytes(b'keep')
            worker = self.module.FileBatchOpWorker('permanent_delete', [str(selected)])
            worker.run()
            self.assertEqual((worker.ok_count, worker.fail_count), (1, 0))
            self.assertFalse(selected.exists())
            self.assertEqual(neighbor.read_bytes(), b'keep')

    def test_retry_remove_recovers_and_has_finite_attempts(self):
        """短暂删除失败允许重试，持续失败达到上限后抛错，不无限循环。

        删除、权限修复和等待均模拟，不修改实际文件权限。
        """
        worker = self.module.FileBatchOpWorker
        remove = Mock(side_effect=[PermissionError('busy'), None])
        with patch.object(worker, '_clear_readonly') as clear, patch.object(self.module.time, 'sleep'):
            worker._retry_remove_once_cleared(remove, 'unused', retries=2)
            self.assertEqual(remove.call_count, 2)
            clear.assert_called_once_with('unused')
            remove.reset_mock(side_effect=True)
            remove.side_effect = PermissionError('busy')
            with self.assertRaises(PermissionError):
                worker._retry_remove_once_cleared(remove, 'unused', retries=2)
            self.assertEqual(remove.call_count, 3)

    def test_parallel_task_errors_do_not_drop_other_tasks(self):
        """真实线程池中一个任务异常时，其余任务仍执行，错误携带失败任务名称。"""
        worker = self.module.FileBatchOpWorker('copy', [], max_workers=2)
        completed = []
        lock = threading.Lock()

        def execute(task):
            if task == 3:
                raise OSError('failed-task')
            with lock:
                completed.append(task)

        errors = worker._run_parallel_file_tasks(list(range(20)), execute, str)
        self.assertEqual(set(completed), set(range(20)) - {3})
        self.assertEqual(worker.done_units, 20)
        self.assertEqual(errors, ['3: failed-task'])

    def test_compare_type_mismatch_read_failure_and_cancel(self):
        """目录比较报告文件与目录类型冲突、读取错误；预先取消则不产生差异。"""
        with tempfile.TemporaryDirectory() as directory:
            left, right = Path(directory) / 'left', Path(directory) / 'right'
            left.mkdir()
            right.mkdir()
            (left / 'kind').mkdir()
            (right / 'kind').write_bytes(b'file')
            (left / 'locked').write_bytes(b'left')
            (right / 'locked').write_bytes(b'test')
            results = []
            with patch('builtins.open', side_effect=PermissionError('test-locked')):
                self.module._compare_directories(str(left), str(right), threading.Event(), results.append)
            states = {row[0]: row[1] for row in results}
            self.assertEqual(states['kind'], self.module.tr('类型不同'))
            self.assertIn('test-locked', states['locked'])
            cancelled = threading.Event()
            cancelled.set()
            results.clear()
            self.module._compare_directories(str(left), str(right), cancelled, results.append)
            self.assertEqual(results, [])

    def test_atomic_write_commit_failure_preserves_original(self):
        """原子写入提交失败时保留原文件，并清除已经写好的临时文件。"""
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / 'file'
            target.write_bytes(b'original')
            with patch.object(os, 'replace', side_effect=PermissionError('busy')):
                with self.assertRaises(PermissionError):
                    self.module._atomic_reviewed_write(str(target), b'original', b'new')
            self.assertEqual(target.read_bytes(), b'original')
            self.assertEqual(list(Path(directory).glob('.tabex-write-*')), [])


if __name__ == '__main__':
    unittest.main()
