"""命名工作区：保存、切换、撤销切换与删除。

由 MainWindow 继承；从 mainwindow.py 拆出，行为不变。"""

from contextlib import contextmanager
import time

from PyQt5.QtWidgets import QInputDialog

from ._mainwindow_ref import mainwindow_module as _mw
from .debuglog import debug_print
from .i18n import tr
from .persistence import SessionController


class NamedWorkspaceMixin:
    def _capture_named_workspace(self):
        return SessionController(self)._capture_named_workspace()

    def save_named_workspace(self):
        from PyQt5.QtWidgets import QMessageBox
        name, accepted = QInputDialog.getText(self, tr("保存工作区"), tr("名称"))
        name = name.strip()
        if not accepted or not name:
            return None
        workspaces = self.config.setdefault('named_workspaces', {})
        if name in workspaces and QMessageBox.question(
                self, tr("覆盖工作区"), name, QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No) != QMessageBox.Yes:
            return None
        workspaces[name] = dict(self._capture_named_workspace(), saved_at=time.time())
        self.save_config(immediate=True)
        _mw.show_toast(self, tr("工作区"), tr("已保存"), level="success")
        return name

    def manage_named_workspaces(self):
        from .workspace import WorkspaceManagerDialog
        dialog = WorkspaceManagerDialog(self, self)
        dialog.exec_()
        dialog.deleteLater()

    def _choose_named_workspace(self):
        workspaces = self.config.get('named_workspaces', {})
        if not workspaces:
            _mw.show_toast(self, tr("工作区"), tr("尚未保存工作区"), level="info")
            return None
        name, accepted = QInputDialog.getItem(self, tr("工作区"), tr("名称"), sorted(workspaces), 0, False)
        return name if accepted else None

    @contextmanager
    def _batch_tab_restore(self):
        if getattr(self, '_restoring_tab_batch', False):
            yield  # 切换工作区时会嵌套调用 open_named_workspace。
            return
        self._restoring_tab_batch = True
        try:
            yield
        finally:
            self._restoring_tab_batch = False
            self._refresh_tab_labels()
            for tabs, stack in self._all_groups():
                self._apply_tab_grouping_for_pane(tabs)
                # QStackedWidget 在插入第一页时会临时显示它；只加载最终选中的页。
                tab = stack.currentWidget()
                if tab is not None:
                    tab.load_if_visible()
            self._sync_single_pane_pathbar()
            self.populate_bookmark_bar_menu()
            self.update_navigation_buttons()

    def open_named_workspace(self, name=None, *, state=None):
        if name is None:
            name = self._choose_named_workspace()
        if name is None:
            return
        if state is None:
            state = self.config.get('named_workspaces', {}).get(name)
        if not SessionController.valid_workspace(state):
            _mw.show_toast(self, tr("工作区"), tr("工作区数据无效"), level="warning")
            return
        with self._batch_tab_restore():
            failures = self._append_workspace_groups(state['groups'])
        if 'active_group' in state:
            self._restore_workspace_side(state)
        self.save_pinned_tabs()
        self._schedule_session_snapshot()
        if failures:
            _mw.show_toast(self, tr("工作区"), tr("部分目录无法打开") + ': ' + '\n'.join(failures), level="warning")

    def _append_workspace_groups(self, groups):
        failures = []
        for group_index, group in enumerate(groups[:2]):
            if not group['tabs']:
                continue
            if group_index == 1 and not getattr(self, '_split_active', False):
                self._activate_split_layout()
            target = self.tab_widget if group_index == 0 else self.split_tab_widget
            stack = self._content_stack_for(target)
            opened = []
            for entry in group.get('tabs', []):
                path = entry.get('path', '')
                if not isinstance(path, str) or not path:
                    continue
                index = self.add_new_tab(
                    path, is_shell=bool(entry.get('is_shell')), target_tabwidget=target,
                    activate=False, bookmark_group_color=entry.get('bookmark_group_color', ''),
                    tab_group_separator_after=entry.get('tab_group_separator_after', False),
                    tab_group_separator_color=entry.get('tab_group_separator_color', ''),
                    tab_group_separator_name=entry.get('tab_group_separator_name', ''),
                    tab_group_name=entry.get('tab_group_name', ''),
                    tab_group_collapsed=bool(entry.get('tab_group_collapsed', False)))
                opened.append(index)
                if index < 0:
                    failures.append(path)
                    continue
                tab = stack.widget(index)
                tab.is_pinned = bool(entry.get('is_pinned', False))
            selected = int(group.get('active_index', 0))
            if opened:
                selected = max(0, min(selected, len(opened) - 1))
                if opened[selected] >= 0:
                    target.setCurrentIndex(opened[selected])
        return failures

    def _clear_tabs_for_workspace_switch(self):
        for tab_widget, content_stack in self._all_groups():
            for index in range(content_stack.count() - 1, -1, -1):
                tab = content_stack.widget(index)
                if tab is not None and hasattr(tab, 'cleanup'):
                    try:
                        tab.cleanup()
                    except Exception as error:
                        debug_print(f"[Workspace] Tab cleanup failed during switch: {error}")
                if tab is not None and hasattr(tab, 'set_refresh_active'):
                    try:
                        tab.set_refresh_active(False)
                    except Exception as error:
                        debug_print(f"[Workspace] Refresh shutdown failed during switch: {error}")
                if tab is not None:
                    if hasattr(self, '_undock_single_pathbar'):
                        self._undock_single_pathbar(tab)
                    content_stack.removeWidget(tab)
                    tab.deleteLater()
                _mw._remove_tab_and_page(tab_widget, index)
        if getattr(self, '_split_active', False):
            self._teardown_split_group()
        self._active_pane = None
        self.update_navigation_buttons()

    def switch_named_workspace(self, name, *, state=None):
        if state is None:
            state = self.config.get('named_workspaces', {}).get(name)
        if not SessionController.valid_workspace(state):
            _mw.show_toast(self, tr("工作区"), tr("工作区数据无效"), level="warning")
            return False
        previous = self._capture_named_workspace()
        self._workspace_undo = previous
        self.undo_workspace_action.setEnabled(bool(previous['groups']))
        if not self._replace_workspace(state):
            return False
        _mw.show_toast(self, tr("工作区"), tr("已切换到 {}").format(name), action_text=tr("撤销"),
                   action=lambda: self.undo_workspace_switch(previous))
        return True

    def _replace_workspace(self, state):
        with self._batch_tab_restore():
            self._clear_tabs_for_workspace_switch()
            failures = self._append_workspace_groups(state['groups'])
            if self.tab_widget.count() == 0:
                self.add_new_tab()
        self._restore_workspace_side(state)
        self.save_pinned_tabs()
        self.save_session_snapshot(immediate=True)
        if failures:
            _mw.show_toast(self, tr("工作区"), tr("部分目录无法打开") + ': ' + '\n'.join(failures), level="warning")
            return False
        return True

    def _restore_workspace_side(self, state):
        right = state.get('active_group', 0) == 1 and self._split_active
        self.set_active_pane_to_group(self.split_tab_widget if right else self.tab_widget)

    def undo_workspace_switch(self, expected=None):
        previous = getattr(self, '_workspace_undo', None)
        if not previous or (expected is not None and expected is not previous):
            return False
        if not self._replace_workspace(previous):
            return False
        self._workspace_undo = None
        self.undo_workspace_action.setEnabled(False)
        _mw.show_toast(self, tr("工作区"), tr("已恢复切换前的标签布局"), level="success")
        return True

    def delete_named_workspace(self, name=None):
        from PyQt5.QtWidgets import QMessageBox
        if name is None:
            name = self._choose_named_workspace()
        if name is not None and QMessageBox.question(
                self, tr("删除工作区记录"), name, QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No) == QMessageBox.Yes:
            del self.config['named_workspaces'][name]
            self.save_config(immediate=True)
