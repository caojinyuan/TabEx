"""Native lifecycle exercises; called only by isolated --self-test runs."""

import os
import time


from PyQt5.QtCore import QTimer
from PyQt5.QtWidgets import QApplication, QMessageBox


def lifecycle_steps(check):
    w, root = check.window, check.root
    # 长稳增长排查用：逗号分隔要跳过的步骤组（filetasks / theme / dialogs），默认全部执行。
    skipped = set(filter(None, os.environ.get('TABEX_VALIDATION_SKIP', '').split(',')))

    def ready(tab, path):
        explorer = getattr(tab, 'explorer', None)
        if not getattr(explorer, '_init_ok', False):
            return False
        location = explorer._url_to_path(explorer.property('LocationURL'))
        return check.same_path(tab.current_path, path) and check.same_path(location, path)

    def wait(seconds):
        until = time.monotonic() + seconds
        return lambda: time.monotonic() >= until

    def confirm_retry(panel):
        previous_count = len(panel.records)
        def accept_confirmation():
            box = QApplication.activeModalWidget()
            if isinstance(box, QMessageBox) and box.parent() is panel:
                box.button(QMessageBox.Yes).click()
        QTimer.singleShot(50, accept_confirmation)
        panel.retry_selected()
        if len(panel.records) != previous_count + 1:
            raise AssertionError('Retry confirmation did not start a new task')

    while True:
        left = w.get_current_tab_widget()
        yield 'base view ready', lambda: ready(left, root)
        missing = root / 'missing-location' / 'nested'
        w.add_new_tab(str(missing))
        recovered = w.get_current_tab_widget()
        yield 'initial missing location shows placeholder', lambda: (
            recovered.net_banner.isVisible() and recovered.explorer.isHidden()
            and not recovered.explorer._has_view)
        recovered.on_path_bar_changed(str(root))
        yield 'address parent recovery reaches native folder', lambda: (
            ready(recovered, root) and recovered.explorer.isVisible()
            and recovered._explorer_placeholder.isHidden() and not recovered.net_banner.isVisible())
        recovered._check_folder_size_async(str(root / 'navigation'), True)
        checker = recovered.folder_checker
        if checker is None or not checker.wait(2000):
            raise AssertionError('Folder checker did not finish for queued-navigation test')
        recovered.navigate_to(str(root / 'fixture'), skip_async_check=True)
        yield 'queued old folder check cannot override newer native target', lambda: ready(recovered, root / 'fixture')
        # 本地直达导航不应常驻加载进度条
        recovered.navigate_to(str(root / 'navigation'))
        yield 'local direct navigation finishes without stuck loading bar', lambda: (
            ready(recovered, root / 'navigation') and not recovered.loading_bar.isVisible())
        w.close_tab(w.content_stack.indexOf(recovered))
        yield 'recovered tab closes cleanly', lambda: w.tab_widget.count() == 1 and ready(left, root)
        w.add_new_tab(str(root))
        right = w.get_current_tab_widget()
        yield 'second view ready', lambda: ready(right, root)
        w._enter_split_view()
        w.sync_browse_action.trigger()
        if not w._sync_browse or w.split_controls.isHidden():
            raise AssertionError('Split controls or synchronization not enabled')
        left.explorer.dynamicCall('Navigate(const QString&)', str(root / 'navigation'))
        yield 'left to right native navigation', lambda: (
            ready(left, root / 'navigation') and ready(right, root / 'navigation'))
        right.explorer.dynamicCall('Navigate(const QString&)', str(root))
        yield 'immediate right to left native navigation', lambda: ready(left, root) and ready(right, root)
        right.explorer.dynamicCall('Navigate(const QString&)', str(root / 'navigation' / 'nested'))
        yield 'nested right to left navigation', lambda: (
            ready(left, root / 'navigation' / 'nested') and ready(right, root / 'navigation' / 'nested'))
        left.navigate_to(str(root))
        yield 'return both panes', lambda: ready(left, root) and ready(right, root)
        # 校验左右分屏交换与还原（无损、不触发 COM 重建）
        if not w.swap_split_panes() or not w.swap_split_panes():
            raise AssertionError('Split pane swap did not round-trip')
        w._merge_split_back()
        if w._sync_browse or not w.split_controls.isHidden():
            raise AssertionError('Split state survived merge')
        from .shell_operations import _folder_view, capture_view_state, get_ieb_selected_paths
        restore_root = root / 'navigation' / 'restore-view'
        w.tab_widget.setCurrentIndex(w.content_stack.indexOf(right))
        right.navigate_to(str(restore_root))
        yield 'native view ready for hibernation', lambda: (
            ready(right, restore_root) and _folder_view(right.explorer._browser).ItemCount(2) == 200)
        _folder_view(right.explorer._browser).SelectItem(160, 0x1D)
        _folder_view(right.explorer._browser).SelectItem(155, 1)
        yield 'selection scrolls into view', wait(0.3)
        before = capture_view_state(right.explorer._browser)
        selected = get_ieb_selected_paths(right.explorer._browser)
        if before is None or before.bottom is None or len(selected) != 2:
            raise AssertionError('Could not establish native selection and scroll anchor')
        w.tab_widget.setCurrentIndex(0)
        yield 'background tab inactive', lambda: not right.isVisible() and not right._refresh_active
        if not right.hibernate_shell_view():
            raise AssertionError('Background Shell view did not hibernate')
        w.tab_widget.setCurrentIndex(w.content_stack.indexOf(right))
        yield 'hibernated view wakes', lambda: (
            ready(right, restore_root) and right.explorer._sleep_state is None)
        yield 'restored scroll settles', wait(0.3)
        after = capture_view_state(right.explorer._browser)
        if (after is None or set(get_ieb_selected_paths(right.explorer._browser)) != set(selected)
                or after.focused != before.focused or after.bottom != before.bottom):
            raise AssertionError('Hibernation lost selection, focus or scroll position')
        w.close_tab(w.content_stack.indexOf(right))
        yield 'tab closed', lambda: w.tab_widget.count() == 1 and ready(left, root)

        for cancel in (True, False):
            from .search import _search_cache
            _search_cache.clear()
            w.show_search_dialog()
            dialog = w.search_dialogs[-1]
            dialog.path_input.setText(str(root / 'fixture'))
            dialog.use_everything_cb.setChecked(False)
            dialog.search_filename_cb.setChecked(True)
            dialog.search_content_cb.setChecked(True)
            dialog.file_type_input.clear()
            dialog.search_input.setEditText('sample')
            dialog.start_search()
            thread = dialog.search_thread
            if thread is None:
                raise AssertionError('Search did not start')
            if cancel:
                dialog.stop_search()
            else:
                yield 'search finishes with results', lambda: (
                    not thread.is_alive() and dialog.current_result_count > 0)
            dialog.close()
            yield 'search thread exits', lambda: not thread.is_alive()
            if w.search_dialogs:
                raise AssertionError('Closed search dialog is still tracked')

        panel = w.get_file_task_panel()
        from .search import _search_cache
        _search_cache.clear()
        w.show_search_dialog()
        dialog = w.search_dialogs[-1]
        dialog.path_input.setText(str(root / 'fixture'))
        dialog.use_everything_cb.setChecked(False)
        dialog.search_filename_cb.setChecked(False)
        dialog.search_content_cb.setChecked(True)
        dialog.file_type_input.setText('txt')
        dialog.scope_combo.setCurrentIndex(1)
        dialog.search_input.setEditText('sample')
        dialog.start_search()
        thread = dialog.search_thread
        yield 'project-scoped content preview ready', lambda: (
            not thread.is_alive() and dialog.current_result_count == 1
            and dialog.open_match_button.isEnabled())
        if (dialog.result_model.result_for_row(0).get('line') != 2
                or 'sample match' not in dialog.match_preview.toPlainText()):
            raise AssertionError('Content match line/preview is incorrect')
        dialog.result_filter_input.setText('match.txt')
        if dialog.result_model.rowCount() != 1:
            raise AssertionError('Search live filter did not keep matching row')
        dialog.result_filter_input.clear()
        dialog.close()

        # 校验主题切换、新版弹窗与顶部资源详情弹窗无资源/对象泄漏
        from . import theme as _theme
        saved_theme = _theme._current.id
        for tid in (('obsidian', 'alabaster', saved_theme) if 'theme' not in skipped else ()):
            _theme.set_theme(tid)

        from .bookmarks import BookmarkManagerDialog
        bm_dlg = BookmarkManagerDialog(w.bookmark_manager, w)
        bm_dlg.filter_input.setText('nonexistent-probe')
        bm_dlg.filter_input.clear()
        bm_dlg.close()
        bm_dlg.deleteLater()
        from .batch_rename import BatchRenameDialog
        rn_dlg = BatchRenameDialog([str(root / 'fixture' / 'match.txt')], w)
        rn_dlg.apply_preset('lower')
        rn_dlg.close()
        rn_dlg.deleteLater()
        from .commands import QuickFindPalette
        qf_dlg = QuickFindPalette(w, str(root / 'fixture'), lambda _name: None)
        qf_dlg.query.setText('match')
        yield 'quick find filters current folder', lambda: qf_dlg.results.topLevelItemCount() == 1
        qf_dlg.choose_current()
        if qf_dlg.selected_entry != 'match.txt':
            raise AssertionError('Quick Find selected the wrong file')
        qf_dlg.deleteLater()
        w.show_resource_details_popup()
        popup = getattr(w, '_resource_popup', None)
        if popup is None or not popup.isVisible():
            raise AssertionError('Resource details popup did not open')
        w.show_resource_details_popup()
        if popup.isVisible():
            raise AssertionError('Resource details popup did not toggle closed')
        popup.deleteLater()
        w._resource_popup = None
        from .context_tools import ContextToolsDialog, configured_tools
        tool_dialog = ContextToolsDialog(configured_tools(w.config), w, w._external_tool_context())
        yield 'tool probes complete', lambda: tool_dialog._probe_worker is None
        if not tool_dialog.tool_status.text():
            raise AssertionError('Tool readiness has no visible explanation')
        tool_dialog.preview_arguments()
        if not tool_dialog.argument_preview.toPlainText():
            raise AssertionError('Tool argument preview is empty')
        tool_dialog.close()
        tool_dialog.deleteLater()
        w._rebuild_external_tools_menu()
        actions = w.external_tools_menu.actions()
        if actions[3].isEnabled() or (not actions[0].isEnabled()
                                      and not actions[0].property('unavailable_reason')):
            raise AssertionError('External tool context availability is incorrect')
        w.add_paths_to_basket([str(root / 'fixture' / 'match.txt')] * 2)
        basket = w.get_file_basket()
        if len(basket.all_paths()) != 1:
            raise AssertionError('Basket did not deduplicate paths')
        basket.clear()
        if not (root / 'fixture' / 'match.txt').exists():
            raise AssertionError('Clearing the basket deleted a file')
        from .fileops import DirectoryCompareDialog
        compare = DirectoryCompareDialog(w, str(root / 'compare-left'), str(root / 'compare-right'))
        compare.start_compare()
        yield 'directory differences complete', lambda: not compare.running
        compare.difference_filter.setCurrentIndex(compare.difference_filter.findData('changed'))
        differences = [compare.table.topLevelItem(index) for index in range(compare.table.topLevelItemCount())
                       if not compare.table.topLevelItem(index).isHidden()]
        if len(differences) != 1:
            raise AssertionError('Directory difference filtering is incorrect')
        compare.table.setCurrentItem(differences[0])
        if not compare.view_diff_button.isEnabled():
            raise AssertionError('Content comparison action unavailable for a valid pair')
        compare.close()
        compare.deleteLater()
        import sys
        if sys.executable not in w.runtime_information():
            raise AssertionError('Runtime identity does not show the actual interpreter')

        source, missing = root / 'fixture' / 'sample.bin', root / 'fixture' / 'missing.bin'
        destination = root / 'destination'
        panel.max_running_tasks = 0
        panel.start_task('copy', [str(source)], str(destination))
        panel.cancel_selected()
        yield 'queued copy cancelled', lambda: not panel.has_running_tasks()
        if not panel.records[-1]['cancelled']:
            raise AssertionError('Cancellation was not recorded')
        panel.max_running_tasks = 2
        confirm_retry(panel)
        yield 'cancelled copy resumed', lambda: not panel.has_running_tasks()
        if (destination / source.name).read_bytes() != source.read_bytes():
            raise AssertionError('Resumed copy content mismatch')
        panel.start_task('copy', [str(missing)], str(destination))
        yield 'missing source failure reported', lambda: not panel.has_running_tasks()
        if not panel.records[-1]['failed']:
            raise AssertionError('Missing source was not reported')
        missing.write_bytes(b'retry payload')
        confirm_retry(panel)
        yield 'failed copy retried', lambda: not panel.has_running_tasks()
        if (destination / missing.name).read_bytes() != missing.read_bytes():
            raise AssertionError('Retry copy content mismatch')
        panel.start_task('permanent_delete', [str(destination / source.name),
                                             str(destination / missing.name), str(missing)])
        yield 'temporary output removed', lambda: not panel.has_running_tasks()
        if any(path.exists() for path in (destination / source.name, destination / missing.name, missing)):
            raise AssertionError('Temporary output cleanup failed')
        if 'filetasks' not in skipped:
            yield from _file_task_steps(check, panel, source, destination, wait)
        if 'dialogs' not in skipped:
            from .fileops import CopyConflictDialog
            conflict_dialog = CopyConflictDialog([str(root / 'fixture' / 'match.txt')], str(root / 'fixture'), w)
            conflict_dialog.set_all('newer')
            conflict_dialog.close()
            conflict_dialog.deleteLater()
            from .updates import show_update_dialog
            update_dialog = show_update_dialog(w, {'version': '99.0', 'url': '', 'manifest': None})
            update_dialog.close()
        panel.clear_completed()
        if panel.records or panel.timer.isActive():
            raise AssertionError('Completed task state did not drain')
        panel.hide()
        w.showMinimized()
        QTimer.singleShot(100, w.showMaximized)
        yield 'minimize and restore', lambda: not w.isMinimized() and ready(left, root)
        check.restored = True
        # Allow deferred QObject/COM destruction and filesystem notifications to settle.
        yield 'settling at baseline state', wait(check.settle_seconds)
        yield 'resource checkpoint', None


def _file_task_steps(check, panel, source, destination, wait):
    """v4.54 文件任务：暂停 / 继续 + 限速、冲突替换（旧文件进回收站）、统一撤销。

    长稳循环中把“移入回收站”重定向到验证目录，避免向用户回收站堆积文件。"""
    w, root = check.window, check.root

    import send2trash as _send2trash
    from unittest import mock
    # 放在 destination 下：若放在当前显示的根目录，反复建删目录会产生大量 Shell 变更通知，
    # 原生视图内存随之增长，掩盖真正的泄漏信号。
    trash = destination / '_trash'
    trash.mkdir(exist_ok=True)
    counter = iter(range(1 << 30))

    def fake_trash(path):
        os.replace(path, trash / f'{next(counter)}-{os.path.basename(path)}')

    trash_patch = mock.patch.object(_send2trash, 'send2trash', fake_trash)
    trash_patch.start()
    try:
        conflict_dir = destination / 'conflict'
        conflict_dir.mkdir(exist_ok=True)
        (conflict_dir / source.name).write_bytes(b'old target')
        panel.set_speed_limit(4 << 20, persist=False)
        panel.start_task('copy', [str(source)], str(conflict_dir),
                         conflict_actions={str(source): 'overwrite'})
        worker = panel.records[-1]['worker']
        panel.select_record(panel.records[-1])
        panel.toggle_pause_selected()
        yield 'copy paused', wait(0.3)
        if not worker.paused:
            raise AssertionError('Copy did not pause')
        panel.toggle_pause_selected()
        yield 'paused copy resumed and replaced target', lambda: not panel.has_running_tasks()
        panel.set_speed_limit(0, persist=False)
        if (conflict_dir / source.name).read_bytes() != source.read_bytes():
            raise AssertionError('Overwrite did not replace the target content')
        if not panel.records[-1].get('undo_entry'):
            raise AssertionError('Replacing copy was not recorded for undo')
        entry = panel.journal.get(panel.records[-1]['undo_entry'])
        if len(entry.replaced) != 1:
            raise AssertionError('Replaced target was not recorded')
        undo_target = destination / 'undo-move'
        undo_target.mkdir(exist_ok=True)
        moving = root / 'fixture' / 'move-me.txt'
        moving.write_text('move', encoding='utf-8')
        panel.start_task('move', [str(moving)], str(undo_target))
        yield 'move for undo finished', lambda: not panel.has_running_tasks()
        with mock.patch('tabexplorer.mainwindow._confirm_file_preview', return_value=True):
            w.undo_last_file_operation()
        yield 'move undone', lambda: not panel.has_running_tasks() and moving.exists()
        if (undo_target / moving.name).exists():
            raise AssertionError('Undo left the moved file at the destination')
        moving.unlink()
        panel.start_task('permanent_delete', [str(conflict_dir), str(undo_target), str(trash)])
        yield 'conflict output removed', lambda: not panel.has_running_tasks()
    finally:
        trash_patch.stop()
    if conflict_dir.exists() or undo_target.exists() or trash.exists():
        raise AssertionError('Conflict output cleanup failed')
