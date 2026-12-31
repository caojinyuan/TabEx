"""Scope consistency, external tool readiness, file collections and runtime identity."""

import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import threading
import time
import types
import unittest
from unittest.mock import Mock, patch

from PyQt5.QtCore import QCoreApplication, QEvent, QItemSelectionModel, Qt
from PyQt5.QtGui import QFont
from PyQt5.QtWidgets import QApplication, QMessageBox, QTreeWidgetItem, QWidget
from PyQt5.QtTest import QTest

from tabexplorer import context_tools as tools
from tabexplorer import search
from tabexplorer import widgets
from tabexplorer import i18n
from tabexplorer.file_basket import FileBasketDialog
from tabexplorer.fileops import DirectoryCompareDialog, FileTaskPanel
from tabexplorer.mainwindow import MainWindow


class QtTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.qt = QApplication.instance() or QApplication([])

    def wait_for(self, condition, timeout=5):
        deadline = time.monotonic() + timeout
        while not condition() and time.monotonic() < deadline:
            self.qt.processEvents()
            QTest.qWait(5)
        self.assertTrue(condition())


class ProjectSearchTests(QtTests):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        self.root = Path(self.directory.name)
        self.rg = search.detect_ripgrep()
        self.assertTrue(self.rg)
        self.names = ('src/a.txt', '.hidden.txt', 'build/b.txt', 'nested/node_modules/dep.txt',
                      'ignored.txt', 'keep.log')
        for name in self.names:
            file = self.root / name
            file.parent.mkdir(parents=True, exist_ok=True)
            file.write_text('needleneedle\n', encoding='utf-8')
        (self.root / '.gitignore').write_text('ignored.txt\n', encoding='utf-8')

    def run_search(self, project=False, exclusions=(), filename=False, keyword='needle', **options):
        task = search._SearchTask(str(self.root), None, 100, self.rg, project, exclusions)
        task.run(keyword, filename, True, '*.txt', None, False, False, False,
                 options.get('regex', False), None)
        messages = []
        while not task.result_queue.empty():
            messages.append(task.result_queue.get_nowait())
        rows = [row for message in messages if message['type'] == 'result_batch' for row in message['items']]
        return {Path(row['path']).relative_to(self.root).as_posix() for row in rows}, messages

    def test_project_ignores_hidden_build_dependencies_and_gitignored_even_with_extension_filter(self):
        files, messages = self.run_search(project=True)
        self.assertEqual(files, {'src/a.txt'})
        self.assertFalse(any('搜索未完成' in message.get('text', '') for message in messages))
        all_files, _messages = self.run_search()
        self.assertEqual(all_files, set(self.names) - {'keep.log'})

    def test_fresh_search_finds_firmware_logs_and_documents_and_preset_is_opt_in(self):
        for ext in ('bin', 's19', 'pdf', 'log', 'c'):
            (self.root / ('board.' + ext)).write_bytes(b'sample')
        with patch.object(search, 'detect_everything', return_value=None):
            dialog = search.SearchDialog(str(self.root))
        self.addCleanup(dialog.close)
        dialog.search_input.setCurrentText('board')
        dialog.start_search()
        self.wait_for(lambda: not dialog.is_searching)
        self.assertEqual({Path(row['path']).suffix for row in dialog.result_model.snapshot_rows()},
                         {'.bin', '.s19', '.pdf', '.log', '.c'})
        dialog._rebuild_presets_menu()
        next(a for a in dialog.presets_menu.actions() if a.text() == search.tr("工程源码（文件类型）")).trigger()
        self.assertEqual(dialog.search_input.currentText(), 'board')
        dialog.start_search()
        self.wait_for(lambda: not dialog.is_searching)
        self.assertEqual([Path(row['path']).suffix for row in dialog.result_model.snapshot_rows()], ['.c'])

    def test_compact_search_keeps_room_for_results_and_full_labels_in_large_english_font(self):
        old_font, old_language = self.qt.font(), i18n._app_language
        self.addCleanup(self.qt.setFont, old_font)
        self.addCleanup(i18n._set_app_language, old_language)
        i18n._set_app_language('en')
        self.qt.setFont(QFont('Microsoft YaHei UI', 14))
        with patch.object(search, 'detect_everything', return_value=None):
            dialog = search.SearchDialog(str(self.root))
        self.addCleanup(dialog.close)
        dialog.resize(640, 520)
        dialog.show()
        self.qt.processEvents()
        # 勾选项固定排在同一行；大号英文字体下窗口按需加宽，而不是把勾选项拆成多行。
        width = dialog.width()
        self.assertGreaterEqual(dialog.result_list.viewport().height(),
                                4 * dialog.result_list.verticalHeader().defaultSectionSize())
        checks = (dialog.search_filename_cb, dialog.search_content_cb, dialog.match_case_cb,
                  dialog.match_whole_word_cb, dialog.use_regex_cb)
        self.assertEqual(len({check.geometry().top() for check in checks}), 1)
        dialog.more_filters.click()
        self.qt.processEvents()
        self.assertEqual(dialog.width(), width)
        for check in checks:
            self.assertTrue(check.isVisible())
            self.assertGreaterEqual(check.width(), check.sizeHint().width(), check.text())

    def test_exclusions_override_extension_include_in_all_mode(self):
        exclusions = search.parse_search_exclusions('build/;node_modules/;ignored.txt')
        files, _messages = self.run_search(exclusions=exclusions)
        self.assertEqual(files, {'src/a.txt', '.hidden.txt'})
        self.assertEqual(search.parse_search_exclusions(r'build\;build/;*.log'),
                         ('**/build/**', '*.log'))
        with self.assertRaises(ValueError):
            search.parse_search_exclusions('!*.txt')

    def test_joined_search_deduplicates_nested_roots_and_keeps_other_results_on_error(self):
        other = self.root / 'other'
        other.mkdir()
        (other / 'note.txt').write_text('needle')
        with patch.object(search, 'detect_everything', return_value=None):
            dialog = search.SearchDialog(str(self.root))
        self.addCleanup(dialog.close)
        dialog.path_input.setText(' | '.join(map(str, (self.root / 'src', self.root / 'missing', self.root))))
        dialog.scope_combo.setCurrentIndex(1)
        dialog.file_type_input.setText('*.txt')
        dialog.search_filename_cb.setChecked(False)
        dialog.search_content_cb.setChecked(True)
        dialog.search_input.setCurrentText('needle')
        dialog.start_search()
        self.wait_for(lambda: not dialog.is_searching)
        self.assertCountEqual([Path(row['path']).name for row in dialog.result_model.snapshot_rows()],
                              ['a.txt', 'note.txt'])
        self.assertIn('missing', dialog.status_label.text())

    def test_expand_uses_original_search_and_opens_selected_line(self):
        path = self.root / 'src' / 'a.txt'
        path.write_text('first needle\nNEEDLE\nthird needle\n', encoding='utf-8')
        dialog = search.SearchDialog(str(path.parent))
        self.addCleanup(dialog.close)
        dialog.search_content_cb.setChecked(True)
        dialog.match_case_cb.setChecked(True)
        dialog.search_input.setCurrentText('needle')
        dialog.start_search()
        self.wait_for(lambda: not dialog.is_searching)
        dialog.search_input.setCurrentText('changed')
        dialog.expand_matches.click()
        self.wait_for(lambda: dialog._match_worker is None)
        self.assertEqual([row['line'] for row in dialog._expanded_rows], [1, 3])
        dialog.match_lines.setCurrentIndex(dialog.match_lines.model().index(1))
        with patch.object(tools, 'launch_context_tool') as launch:
            dialog.open_match_button.click()
        context = launch.call_args.args[2]
        self.assertEqual((context.selected, context.line, context.column), ((str(path),), 3, 7))
        dialog.expand_matches.click()
        self.assertTrue(dialog.match_lines.isHidden())

    def test_filename_listing_and_python_regex_fallback_keep_identical_scope(self):
        task = search._SearchTask(str(self.root), None, 100, self.rg, True)
        entries = list(search.iter_search_entries(task))
        self.assertEqual({name for _root, _dirs, files in entries for name in files}, {'a.txt', 'keep.log'})
        with patch.object(search.os, 'walk', side_effect=AssertionError('unscoped traversal')):
            files, messages = self.run_search(project=True, keyword=r'(needle)\1', regex=True)
        self.assertEqual(files, {'src/a.txt'})
        self.assertTrue(any(search.tr("ripgrep 不可用，已回退到普通搜索: {}").split('{}')[0]
                            in message.get('text', '') for message in messages))

    def test_scoped_enumerator_releases_process_when_closed_early(self):
        task = search._SearchTask(str(self.root), None, 100, self.rg, True)
        entries = search.iter_search_entries(task)
        self.assertTrue(next(entries)[2])
        entries.close()
        self.assertFalse(any(thread.name == 'rg-output' for thread in threading.enumerate()))

    def test_unavailable_scoped_engine_reports_error_instead_of_broadening_scope(self):
        task = search._SearchTask(str(self.root), None, 100, None, True)
        with patch.object(search.os, 'walk') as walk:
            task.run('needle', True, True)
            walk.assert_not_called()
        messages = list(task.result_queue.queue)
        self.assertTrue(any(search.tr("工程模式和排除规则需要 ripgrep，请恢复组件或使用全量搜索")
                            in message.get('text', '') for message in messages))

    def test_presets_roundtrip_scope_and_disable_everything(self):
        with patch.object(search, 'detect_everything', return_value='es.exe'):
            dialog = search.SearchDialog(str(self.root))
        self.addCleanup(dialog.deleteLater)
        self.addCleanup(dialog._release_search_resources)
        dialog.scope_combo.setCurrentIndex(1)
        dialog.exclusions_input.setText('vendor/;*.log')
        self.assertFalse(dialog.use_everything_cb.isChecked())
        self.assertFalse(dialog.use_everything_cb.isEnabled())
        preset = dialog._current_search_conditions()
        dialog.scope_combo.setCurrentIndex(0)
        dialog.exclusions_input.clear()
        self.assertTrue(dialog.use_everything_cb.isEnabled())
        dialog.apply_search_preset(preset)
        self.assertTrue(dialog.scope_combo.currentData())
        self.assertEqual(dialog.exclusions_input.text(), 'vendor/;*.log')


class ToolReadinessTests(QtTests):
    def setUp(self):
        self.old_cache = dict(tools._tool_readiness)
        tools._tool_readiness.clear()
        self.addCleanup(self.restore_cache)

    def restore_cache(self):
        tools._tool_readiness.clear()
        tools._tool_readiness.update(self.old_cache)

    def test_probe_deduplicates_programs_and_reports_failure(self):
        worker = tools.ToolProbeWorker(['Code.exe', 'Code.exe', 'WinMergeU.exe'])
        results = []
        worker.completed.connect(results.append)
        with patch.object(tools, 'resolve_program', side_effect=[r'C:\Code.exe', FileNotFoundError('missing')]) as resolve:
            worker.run()
        self.assertEqual(resolve.call_count, 2)
        self.assertEqual(results[0]['Code.exe'], (r'C:\Code.exe', ''))
        self.assertIn('missing', results[0]['WinMergeU.exe'][1])

    def test_per_user_winmerge_installation_is_detected(self):
        expected = r'C:\Local\Programs\WinMerge\WinMergeU.exe'
        with patch.dict(os.environ, {'LOCALAPPDATA': r'C:\Local'}), \
                patch.object(tools.shutil, 'which', return_value=None), \
                patch.object(tools.os.path, 'isfile', side_effect=lambda path: path == expected):
            self.assertEqual(tools.resolve_program('WinMergeU.exe'), expected)

    def test_dialog_detection_preview_and_download_do_not_launch_tools(self):
        def resolve(program):
            if program == 'Code.exe':
                return r'C:\VS Code\Code.exe'
            raise FileNotFoundError('missing WinMerge')

        with patch.object(tools, 'resolve_program', side_effect=resolve), \
                patch.object(tools.subprocess, 'Popen') as launch:
            dialog = tools.ContextToolsDialog(tools.default_tools(), context=tools.ToolContext(
                cwd=r'C:\project', selected=(r'C:\project\a & b.txt', r'C:\project\c.txt')))
            self.addCleanup(dialog.deleteLater)
            self.wait_for(lambda: dialog._probe_worker is None)
            self.assertIn(search.tr("已就绪"), dialog.list.item(0).text())
            self.assertIn(search.tr("未安装或未找到"), dialog.list.item(3).text())
            dialog.list.setCurrentRow(5)
            dialog.preview_arguments()
            self.assertIn('--diff', dialog.argument_preview.toPlainText())
            self.assertIn('a & b.txt', dialog.argument_preview.toPlainText())
            dialog.list.setCurrentRow(3)
            with patch.object(tools.QDesktopServices, 'openUrl', return_value=True) as open_url:
                dialog.open_download_page()
                self.assertEqual(open_url.call_args.args[0].toString(), 'https://winmerge.org/downloads/')
            dialog.program.setText(r'C:\moved\WinMergeU.exe')
            dialog.detect_tools()
            self.wait_for(lambda: dialog._probe_worker is None)
            self.assertIn(search.tr("路径失效"), dialog.list.item(3).text())
            launch.assert_not_called()


class LabelsAndBookmarksTests(QtTests):
    def test_colors_round_trip_filter_locate_and_remove_without_touching_files(self):
        from tabexplorer.file_tags import FileTagsDialog
        from tabexplorer.persistence import ConfigStore
        with tempfile.TemporaryDirectory() as tmp:
            owner = QWidget()
            self.addCleanup(owner.deleteLater)
            store = ConfigStore(os.path.join(tmp, 'config.json'))
            owner.config = {}
            owner.save_config = lambda immediate: store.save(owner.config)
            owner.add_new_tab = Mock()
            owner.get_active_group_tabwidget = Mock(return_value=None)
            source = Path(tmp) / 'item.txt'
            source.write_text('keep')
            dialog = FileTagsDialog(owner, [str(source), tmp])
            dialog.apply_button.click()
            self.addCleanup(i18n._set_app_language, i18n._app_language)
            owner.config = store.load()
            dialog = FileTagsDialog(owner, [str(source).upper()])
            dialog.color.setCurrentIndex(dialog.color.findData('blue'))
            dialog.apply_button.click()
            self.assertEqual(dialog.table.topLevelItemCount(), 2)
            dialog.filter_color.setCurrentIndex(dialog.filter_color.findData('red'))
            self.assertEqual(dialog.table.topLevelItemCount(), 1)
            self.assertEqual(dialog.table.topLevelItem(0).text(2), tmp)
            dialog.filter_color.setCurrentIndex(0)
            dialog.filter_text.setText('item')
            dialog.table.setCurrentItem(dialog.table.topLevelItem(0))
            dialog.remove_button.click()
            self.assertEqual(store.load()['file_color_tags'], {tmp: 'red'})
            self.assertEqual(source.read_text(), 'keep')
            dialog.filter_text.clear()
            dialog.table.itemDoubleClicked.emit(dialog.table.topLevelItem(0), 0)
            owner.add_new_tab.assert_called_once_with(os.path.dirname(tmp), select_file=os.path.basename(tmp),
                                                       target_tabwidget=None)

    def test_bookmark_check_normalizes_urls_skips_separators_and_filters_without_edits(self):
        from tabexplorer.bookmarks import BookmarkManagerDialog
        with tempfile.TemporaryDirectory() as tmp:
            entries = [
                {'type': 'url', 'url': tmp, 'name': 'A'},
                {'type': 'url', 'url': Path(tmp).as_uri(), 'name': 'B'},
                {'type': 'url', 'url': os.path.join(tmp, 'missing'), 'name': 'C'},
                {'type': 'url', 'url': tmp, 'name': 'Group', 'is_group_separator': True},
            ]
            manager = Mock()
            manager.get_tree.return_value = {'bookmark_bar': {'children': entries}}
            dialog = BookmarkManagerDialog(manager)
            self.addCleanup(dialog.deleteLater)
            dialog.health_btn.click()
            self.wait_for(lambda: dialog._health_worker is None)
            rows = [dialog.tree.topLevelItem(i) for i in range(4)]
            self.assertIn(i18n.tr("重复书签"), rows[0].text(3))
            self.assertIn(i18n.tr("重复书签"), rows[1].text(3))
            self.assertEqual(rows[2].text(3), i18n.tr("路径已失效"))
            self.assertEqual(rows[3].text(3), '')
            dialog.filter_input.setText(i18n.tr("路径已失效"))
            self.assertEqual([r for r in rows if not r.isHidden()], [rows[2]])
            manager.save_bookmarks.assert_not_called()

    def test_offline_share_is_not_treated_as_missing_and_network_check_is_opt_in(self):
        from tabexplorer.bookmarks import _bookmark_health
        url = r'\\server\share\folder'
        with patch('tabexplorer.bookmarks.os.stat', side_effect=FileNotFoundError) as probe:
            self.assertEqual(_bookmark_health(url, False), i18n.tr("网络位置（未检查）"))
            probe.assert_not_called()
            self.assertEqual(_bookmark_health(url, True), i18n.tr("网络不可达或无法确认"))
        with patch('tabexplorer.bookmarks.os.stat', side_effect=[FileNotFoundError(), Mock()]):
            self.assertEqual(_bookmark_health(url, True), i18n.tr("路径已失效"))


class CompareAndBasketTests(QtTests):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        self.root = Path(self.directory.name)
        self.left = self.root / 'left'
        self.right = self.root / 'right'
        self.target = self.root / 'target'
        for directory in (self.left, self.right, self.target):
            directory.mkdir()
        (self.left / 'same.txt').write_text('left')
        (self.right / 'same.txt').write_text('right')
        self.owner = QWidget()
        self.owner.config = {}
        self.owner.get_active_pane = lambda: types.SimpleNamespace(current_path=str(self.target))
        self.panel = FileTaskPanel(self.owner)
        self.owner.get_file_task_service = lambda: self.panel.service
        self.owner.show_file_tasks = Mock()
        self.owner.add_paths_to_basket = Mock()
        self.addCleanup(self.owner.deleteLater)

    def test_project_comparison_copies_only_included_files_and_invalidates_on_rule_change(self):
        for name in ('src/new.c', 'src/temp.log', 'src/build/output.c', 'ignored.c'):
            path = self.left / name
            path.parent.mkdir(exist_ok=True, parents=True)
            path.write_text('new')
        (self.left / '.gitignore').write_text('ignored.c\n')
        dialog = DirectoryCompareDialog(self.owner, str(self.left), str(self.right))
        self.addCleanup(dialog.close)
        dialog.project_mode.setChecked(True)
        dialog.exclusions_input.setText('*.log')
        dialog.start_compare()
        self.wait_for(lambda: not dialog.running)
        rows = [dialog.table.topLevelItem(i) for i in range(dialog.table.topLevelItemCount())]
        self.assertCountEqual([r.text(0) for r in rows], ['same.txt', os.path.join('src', 'new.c')])
        dialog.table.setCurrentItem(next(r for r in rows if r.text(0).endswith('.c')))
        with patch.object(QMessageBox, 'question', return_value=QMessageBox.Yes):
            dialog.copy_selected(True)
        self.wait_for(lambda: not self.panel.service.has_running_tasks())
        self.assertEqual([p.name for p in (self.right / 'src').iterdir()], ['new.c'])
        dialog.project_mode.setChecked(False)
        self.assertEqual(dialog.table.topLevelItemCount(), 0)
        self.assertFalse(dialog.copy_right_button.isEnabled())

    def test_compare_filters_and_opens_exact_file_pair_without_copying(self):
        dialog = DirectoryCompareDialog(self.owner, str(self.left), str(self.right))
        self.addCleanup(dialog.deleteLater)
        dialog._compared_roots = (str(self.left), str(self.right))  # fixture rows from a completed scan
        rows = [
            QTreeWidgetItem(['same.txt', search.tr('内容不同'), str(self.left / 'same.txt'), str(self.right / 'same.txt')]),
            QTreeWidgetItem(['only.txt', search.tr('仅左侧'), str(self.left / 'only.txt'), '']),
            QTreeWidgetItem(['bad.txt', 'read error', '', '']),
        ]
        dialog.table.addTopLevelItems(rows)
        dialog.table.setCurrentItem(rows[0])
        self.assertTrue(dialog.view_diff_button.isEnabled())
        with patch.object(tools, 'launch_context_tool') as launch:
            dialog.view_content_difference()
            tool, context = launch.call_args.args[1:]
            self.assertEqual(tool['id'], 'vscode-diff')
            self.assertEqual(context.selected, (str(self.left / 'same.txt'), str(self.right / 'same.txt')))
            self.assertEqual(self.panel.records, [])
        dialog.difference_filter.setCurrentIndex(dialog.difference_filter.findData('left'))
        self.assertTrue(rows[0].isHidden())
        self.assertFalse(rows[1].isHidden())
        self.assertEqual(dialog.table.selectedItems(), [])
        self.assertFalse(dialog.view_diff_button.isEnabled())
        dialog.difference_filter.setCurrentIndex(dialog.difference_filter.findData('other'))
        self.assertFalse(rows[2].isHidden())

    def test_task_service_prunes_oldest_finished_records(self):
        service = self.panel.service
        service.max_finished_records = 2
        keys = []
        for _ in range(3):
            service.start_task('copy', [str(self.left / 'same.txt')], str(self.target))
            keys.append(service.records[-1]['id'])
            self.wait_for(lambda: not service.has_running_tasks())
        self.assertEqual([record['id'] for record in service.records], keys[1:])
        self.assertEqual(self.panel.table.topLevelItemCount(), 2)

    def test_comparison_roots_stay_bound_through_confirmation_and_restart(self):
        d = DirectoryCompareDialog(self.owner, str(self.left), str(self.right))
        self.addCleanup(d.close)
        d.start_compare()
        self.wait_for(lambda: not d.running)
        def select():
            row = next(d.table.topLevelItem(i) for i in range(d.table.topLevelItemCount())
                       if d.table.topLevelItem(i).text(0) == 'same.txt')
            d.table.setCurrentItem(row)
            self.assertTrue(d.copy_right_button.isEnabled())
        select()
        with patch.object(self.panel, 'start_task') as task, \
                patch.object(QMessageBox, 'question', side_effect=lambda *a: (
                    d.paths[1].setText(str(self.target)), QMessageBox.Yes)[1]):
            d.copy_selected(True)
            self.assertFalse(d.copy_right_button.isEnabled())
            self.assertEqual(d.table.topLevelItemCount(), 0)
            d.paths[1].setText(str(self.right))
            d.copy_selected(True)
            task.assert_not_called()
        d.start_compare()
        self.wait_for(lambda: not d.running)
        select()

    def test_repeat_compare_detects_changed_bytes_with_preserved_size_and_time(self):
        from tabexplorer.fileops import _compare_directories
        a, b = self.left / 'same.txt', self.right / 'same.txt'
        for p in (a, b):
            p.write_bytes(b'AAAA')
        def changes():
            rows = []
            _compare_directories(str(self.left), str(self.right), threading.Event(), rows.append)
            return {r[0] for r in rows}
        self.assertNotIn(a.name, changes())
        old = b.stat()
        b.write_bytes(b'BBBB')
        os.utime(b, ns=(old.st_atime_ns, old.st_mtime_ns))
        self.assertIn(a.name, changes())

    def test_checksum_ui_exports_relative_names_and_reports_changes_and_missing_files(self):
        import hashlib
        basket = FileBasketDialog(self.owner)
        manifest = self.root / 'checksums.json'
        paths = [self.left / 'same.txt', self.right / 'same.txt', self.left / 'only.txt']
        paths[2].write_bytes(b'unchanged')
        basket.add_paths([str(p) for p in paths])
        self.assertFalse(manifest.exists())
        with patch('tabexplorer.file_basket.QFileDialog.getSaveFileName', return_value=(str(manifest), '')):
            basket.export_button.click()
            self.wait_for(lambda: basket._checksum_worker is None)
        self.assertTrue(manifest.is_file(), basket.checksum_report.toPlainText())
        data = json.loads(manifest.read_bytes())
        self.assertEqual(data['files'][0], {'path': 'left/same.txt', 'size': 4,
                                           'sha256': hashlib.sha256(b'left').hexdigest()})
        paths[0].write_bytes(b'LEFT')
        paths[1].unlink()
        with patch('tabexplorer.file_basket.QFileDialog.getOpenFileName', return_value=(str(manifest), '')):
            basket.verify_button.click()
            self.wait_for(lambda: basket._checksum_worker is None)
        report = basket.checksum_report.toPlainText()
        self.assertIn(search.tr("校验完成：通过 {}，失败 {}。").format(1, 2), report)
        self.assertIn('left/same.txt', report)
        self.assertIn('right/same.txt', report)

    def test_cancelled_checksum_keeps_manifest_and_invalid_paths_are_rejected(self):
        from tabexplorer import checksums
        manifest = self.root / 'manifest.json'
        manifest.write_bytes(b'previous manifest')
        with self.assertRaises(InterruptedError):
            checksums.export_manifest(manifest, [self.left / 'same.txt'], cancelled=lambda: True)
        self.assertEqual(manifest.read_bytes(), b'previous manifest')
        with self.assertRaises(ValueError):
            checksums.export_manifest(manifest, [manifest])
        with self.assertRaises(ValueError):
            checksums.export_manifest(self.right / 'report.json', [self.left / 'same.txt'])
        manifest.write_text(json.dumps({'format': checksums.FORMAT, 'files': [
            {'path': '../out.txt', 'size': 0, 'sha256': 'a' * 64}]}))
        with self.assertRaises(ValueError), patch.object(checksums, '_digest', side_effect=AssertionError):
            checksums.verify_manifest(manifest)

    def test_basket_deduplicates_references_and_removal_never_deletes_files(self):
        basket = FileBasketDialog(self.owner)
        paths = [str(self.left / 'same.txt'), str(self.right / 'same.txt')]
        self.assertEqual(basket.add_paths(paths + paths), 2)
        basket.table.setCurrentItem(basket.table.topLevelItem(0))
        self.assertEqual(basket.selected_or_all_paths(), paths[:1])
        basket.remove_selected()
        self.assertEqual(basket.all_paths(), paths[1:])
        basket.clear()
        self.assertEqual(basket.all_paths(), [])
        self.assertTrue(all(Path(path).exists() for path in paths))

    def test_basket_copy_reuses_tasks_preserves_collisions_and_reports_missing_source(self):
        basket = FileBasketDialog(self.owner)
        paths = [str(self.left / 'same.txt'), str(self.right / 'same.txt'), str(self.root / 'gone.txt')]
        basket.add_paths(paths)
        with patch.object(QMessageBox, 'question', return_value=QMessageBox.Yes):
            basket.copy_to_current()
        self.wait_for(lambda: self.panel.records and self.panel.records[-1]['done'])
        self.assertEqual({path.read_text() for path in self.target.iterdir()}, {'left', 'right'})
        self.assertIn(paths[-1], self.panel.records[-1]['failed'])
        self.assertEqual(basket.all_paths(), paths)
        self.owner.show_file_tasks.assert_called_once()

    def test_search_multi_selection_can_be_collected(self):
        dialog = search.SearchDialog(str(self.root), self.owner)
        self.addCleanup(dialog.deleteLater)
        self.addCleanup(dialog._release_search_resources)
        paths = [str(self.left / 'same.txt'), str(self.right / 'same.txt')]
        dialog._append_results_to_table([{'path': path, 'name': path} for path in paths])
        for row in range(2):
            dialog.result_list.selectionModel().select(
                dialog.result_model.index(row, 0), QItemSelectionModel.Select | QItemSelectionModel.Rows)
        dialog.basket_button.click()
        self.assertEqual(set(self.owner.add_paths_to_basket.call_args.args[0]), set(paths))

    def test_sorting_search_results_preserves_the_files_selected_for_collection(self):
        dialog = search.SearchDialog(str(self.root), self.owner)
        self.addCleanup(dialog.deleteLater)
        self.addCleanup(dialog._release_search_resources)
        rows = [{'path': str(self.root / name), 'name': name} for name in ('b.txt', 'a.txt', 'c.txt')]
        dialog._append_results_to_table(rows)
        dialog.result_list.selectionModel().select(
            dialog.result_model.index(2, 0), QItemSelectionModel.Select | QItemSelectionModel.Rows)
        before = set(dialog.selected_result_paths())
        dialog.result_model.sort(0, Qt.AscendingOrder)
        self.assertEqual(set(dialog.selected_result_paths()), before)
        dialog.basket_button.click()
        self.assertEqual(set(self.owner.add_paths_to_basket.call_args.args[0]), before)

    def test_destroyed_dialog_does_not_leave_a_stale_notification(self):
        owner = QWidget()
        toast = widgets.show_toast(owner, 'Test', 'Task completed')
        owner.deleteLater()
        QCoreApplication.sendPostedEvents(None, QEvent.DeferredDelete)
        self.assertNotIn(toast, widgets._active_toasts)
        widgets._position_toasts()

    def test_collection_layout_fits_both_languages_and_font_scales(self):
        old_font, old_language = self.qt.font(), i18n._app_language
        try:
            for language in ('zh', 'en'):
                for scale in (1, 1.5):
                    with self.subTest(language=language, scale=scale):
                        i18n._set_app_language(language)
                        self.qt.setFont(QFont('Segoe UI', round(9 * scale)))
                        basket = FileBasketDialog(self.owner)
                        width = 800 if scale == 1 else 1000
                        basket.resize(width, 600)
                        basket.show()
                        self.qt.processEvents()
                        try:
                            self.assertEqual(basket.width(), width)
                            for button in (basket.copy_button, basket.paths_button,
                                           basket.remove_button, basket.clear_button):
                                self.assertTrue(basket.rect().contains(button.geometry()))
                        finally:
                            basket.close()
                            basket.deleteLater()
        finally:
            i18n._set_app_language(old_language)
            self.qt.setFont(old_font)


class RuntimeIdentityTests(unittest.TestCase):
    def test_debug_profile_uses_the_same_pinned_runtime_as_start_script(self):
        root = Path(__file__).resolve().parents[1]
        launch = json.loads((root / '.vscode' / 'launch.json').read_text())
        profile = launch['configurations'][0]
        executable = profile['python'].replace('${workspaceFolder}', str(root))
        self.assertEqual(Path(executable).resolve(), Path(sys.executable).resolve())
        self.assertIn("'3.13.13'", (root / 'tools' / 'project_python.ps1').read_text(encoding='utf-8-sig'))
        output = subprocess.check_output(
            [executable, *profile['pythonArgs'], '-c',
             'import sys; print(sys.flags.ignore_environment,sys.flags.no_user_site,sys.flags.utf8_mode)'],
            text=True)
        self.assertEqual(output.strip(), '1 1 1')

    def test_about_identifies_mode_version_startup_and_interpreter(self):
        owner = types.SimpleNamespace(_app_started_at=0)
        with patch.object(sys, 'frozen', False, create=True):
            text = MainWindow.runtime_information(owner)
            self.assertIn(search.tr('源码运行'), text)
            self.assertIn(sys.executable, text)
            self.assertIn('1970', text)
        with patch.object(sys, 'frozen', True, create=True):
            self.assertIn(search.tr('打包 EXE'), MainWindow.runtime_information(owner))


if __name__ == '__main__':
    unittest.main()

class MenuLifecycleTests(QtTests):
    def test_temporary_menus_and_rebuilt_submenus_are_released(self):
        from PyQt5.QtCore import QPoint, QTimer
        from PyQt5.QtWidgets import QMenu, QMenuBar
        from tabexplorer.menus import clear_menu, exec_menu
        owner = QWidget()
        self.addCleanup(owner.deleteLater)
        for _ in range(3):
            menu = QMenu(owner)
            chosen = menu.addAction('a')
            QTimer.singleShot(20, lambda m=menu, a=chosen: (m.setActiveAction(a), m.close()))
            exec_menu(menu, QPoint(0, 0))
        QCoreApplication.sendPostedEvents(None, QEvent.DeferredDelete)
        self.assertEqual(owner.findChildren(QMenu), [])
        bar = QMenuBar(owner)
        for _ in range(4):
            clear_menu(bar)
            bar.addMenu('folder').addMenu('nested')
        QCoreApplication.sendPostedEvents(None, QEvent.DeferredDelete)
        self.assertEqual(len(bar.findChildren(QMenu)), 2)
        self.assertEqual(len(bar.actions()), 1)

    def test_newer_view_mode_schedule_cancels_stale_retries(self):
        from unittest.mock import call
        from tabexplorer.explorer_tab import FileExplorerTab
        host = types.SimpleNamespace(_is_cleaning_up=False,
                                     _set_ieb_current_view_mode=Mock(return_value='unchanged'))
        FileExplorerTab._schedule_view_mode(host, 4, (0, 20), 'details')
        FileExplorerTab._schedule_view_mode(host, 6, (5,), 'tile')
        QTest.qWait(80)
        self.assertEqual(host._set_ieb_current_view_mode.call_args_list, [call(6)])

    def test_minimize_pauses_visible_tabs_and_restore_resumes_only_current(self):
        def make_tab():
            tab = types.SimpleNamespace(_refresh_active=True)
            tab.set_refresh_active = Mock(side_effect=lambda active: setattr(tab, '_refresh_active', active))
            return tab
        left, right, other = make_tab(), make_tab(), make_tab()
        current = {'left': left, 'right': right}
        group = lambda key: (types.SimpleNamespace(currentIndex=lambda: 0),
                             types.SimpleNamespace(widget=lambda _index: current[key]))
        window = types.SimpleNamespace(_all_groups=lambda: [group('left'), group('right')])
        MainWindow._pause_visible_tabs_for_minimize(window)
        self.assertFalse(left._refresh_active or right._refresh_active)
        current['right'] = other
        MainWindow._resume_tabs_after_minimize(window)
        self.assertTrue(left._refresh_active)
        self.assertFalse(right._refresh_active)
        other.set_refresh_active.assert_not_called()
        self.assertEqual(window._minimize_paused_tabs, [])

class ShellSelectionBoundaryTests(QtTests):
    def test_sleep_restore_waits_for_items_but_never_follows_a_new_navigation(self):
        from tabexplorer.shellview import IExplorerBrowserWidget
        view = IExplorerBrowserWidget()
        self.addCleanup(view.deleteLater)
        state = object()
        view._sleep_state = (r'c:\old', state)
        view._restore_generation = view._nav_generation
        view._restore_attempts = 3
        with patch('tabexplorer.shellview.restore_view_state', return_value=False) as restore:
            view._restore_sleep_state()
            self.assertTrue(view._restore_timer.isActive())
            view._nav_generation += 1
            self.wait_for(lambda: view._sleep_state is None)
            restore.assert_called_once_with(view._browser, state, waking=True, wait_for_items=True)

    def test_select_updates_focus_and_guards_only_after_shell_success(self):
        from tabexplorer.explorer_tab import FileExplorerTab
        from tabexplorer.shellview import IExplorerBrowserWidget

        explorer = IExplorerBrowserWidget()
        explorer._browser = object()
        self.addCleanup(explorer.deleteLater)
        self.addCleanup(setattr, explorer, '_browser', None)
        tab = types.SimpleNamespace(
            explorer=explorer, activateWindow=Mock(), raise_=Mock(),
            _arm_selection_guard=Mock(), start_path_sync_timer=Mock(),
            _suppress_auto_refresh=True,
        )
        with patch('tabexplorer.explorer_tab.select_ieb_item_by_name', return_value=False), \
                patch.object(explorer, 'setFocus') as focus:
            self.assertFalse(FileExplorerTab._select_ieb_item_by_name(tab, 'item.txt'))
            focus.assert_not_called()
            tab._arm_selection_guard.assert_not_called()
            self.assertTrue(tab._suppress_auto_refresh)
        with patch('tabexplorer.explorer_tab.select_ieb_item_by_name', return_value=True), \
                patch.object(explorer, 'setFocus') as focus:
            self.assertTrue(FileExplorerTab._select_ieb_item_by_name(tab, 'item.txt'))
            focus.assert_called_once_with(Qt.OtherFocusReason)
            tab._arm_selection_guard.assert_called_once_with()
            tab.start_path_sync_timer.assert_called_once_with(duration_ms=8000)
            self.assertFalse(tab._suppress_auto_refresh)

class ChunkedContentScanTests(unittest.TestCase):
    def test_chunks_keep_boundary_matches_and_utf16_alignment(self):
        import re as _re
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / 'big.txt'
            text = 'x' * 900 + 'BEGIN-' + 'y' * 300 + '-END' + 'z' * 1000
            path.write_bytes(text.encode('utf-8'))
            overlap = search.content_chunk_overlap_bytes(r'BEGIN-y+-END', True)
            chunks = list(search._iter_decoded_chunks(str(path), 'utf-8', 1024, min(overlap, 512), 10 ** 6))
            self.assertTrue(any(_re.search(r'BEGIN-y+-END', chunk) for chunk in chunks))
            # 旧实现按关键词长度×2 重叠时，该跨块正则匹配会漏掉
            narrow = list(search._iter_decoded_chunks(str(path), 'utf-8', 1024, 24, 10 ** 6))
            self.assertFalse(any(_re.search(r'BEGIN-y+-END', chunk) for chunk in narrow))
            wide = Path(directory) / 'wide.txt'
            wide.write_bytes(('a' * 509 + '关键词' + 'b' * 600).encode('utf-16-le'))
            chunks = list(search._iter_decoded_chunks(str(wide), 'utf-16-le', 1024, 17, 10 ** 6))
            self.assertTrue(any('关键词' in chunk for chunk in chunks))
            limited = list(search._iter_decoded_chunks(str(wide), 'utf-16-le', 256, 16, 512))
            self.assertEqual(len(limited), 2)
        self.assertEqual(search.content_chunk_overlap_bytes('abc', False) % 2, 0)
        self.assertGreaterEqual(search.content_chunk_overlap_bytes('a', True), search.REGEX_CHUNK_OVERLAP_BYTES)

class ChatStreamingTests(unittest.TestCase):
    def test_streaming_http_error_closes_response(self):
        import requests
        from tabexplorer.chat import ChatWorker
        response = Mock()
        response.raise_for_status.side_effect = requests.exceptions.HTTPError('500')
        session = Mock()
        session.post.return_value = response
        worker = ChatWorker([], 'http://localhost', '', 'model', stream=True)
        with self.assertRaises(requests.exceptions.HTTPError):
            worker._request(session)
        response.close.assert_called_once_with()

class TabPageReleaseTests(QtTests):
    def test_removing_tabs_releases_placeholder_pages(self):
        from PyQt5.QtWidgets import QTabWidget
        from tabexplorer.mainwindow import _remove_tab_and_page
        tabs = QTabWidget()
        self.addCleanup(tabs.deleteLater)
        for index in range(5):
            tabs.addTab(QWidget(), str(index))
        for _ in range(4):
            _remove_tab_and_page(tabs, 0)
        QCoreApplication.sendPostedEvents(None, QEvent.DeferredDelete)
        self.assertEqual(tabs.count(), 1)
        self.assertEqual(tabs.tabText(0), '4')
        stacked = tabs.findChild(QWidget, 'qt_tabwidget_stackedwidget')
        self.assertEqual(len(stacked.findChildren(QWidget, options=Qt.FindDirectChildrenOnly)), 1)
