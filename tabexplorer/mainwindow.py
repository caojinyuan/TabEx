"""主窗口。"""

import ctypes.wintypes
import json
import os
import socket
import subprocess
import sys
import threading
import time
from contextlib import contextmanager

from PyQt5.QtCore import pyqtSignal, pyqtSlot, QDir, QEvent, Qt, QTimer
from PyQt5.QtGui import QIcon
from PyQt5.QtWidgets import (
    QAction, QApplication, QDialog, QFrame, QHBoxLayout, QInputDialog, QLabel, QMainWindow, QMenu, QPushButton,
    QSizePolicy, QToolButton, QVBoxLayout, QWidget,
)

from . import debuglog as _debuglog
from . import i18n as _i18n
from . import search as _search
from . import theme as _theme
from .menus import clear_menu, exec_menu
from .paths import get_app_config_path
from .i18n import _set_app_language, tr
from .constants import (
    APP_VERSION, ENABLE_AI_MCP, FREQUENT_DIR_SAVE_DELAY_MS, FREQUENT_DIR_SETTLE_MS, HOUSEKEEPING_GC_EVERY_N,
    HOUSEKEEPING_INTERVAL_MS, MAX_ACTIVE_TOASTS, MEMORY_PRESSURE_IDLE_MINUTES, MEMORY_PRESSURE_PERCENT,
    MAX_CLOSED_TABS_HISTORY, MAX_SEARCH_HISTORY, RESOURCE_CRIT_PERCENT, RESOURCE_SAMPLE_INTERVAL_S,
    RESOURCE_WARN_PERCENT, SESSION_SNAPSHOT_DEBOUNCE_MS, SESSION_SNAPSHOT_INTERVAL_MS,
    SESSION_SNAPSHOT_MIN_INTERVAL_MS, SYNC_BROWSE_SETTLE_MS,
)
from .debuglog import debug_print, set_debug_mode, set_explorer_monitor_debug
from .system import (
    get_process_memory_usage_mb, get_process_resources, get_system_cpu_percent, get_system_memory_details,
    get_system_memory_status, get_top_memory_processes, HAS_PYWIN,
    format_file_size,
    is_supported_title_shortcut_path, launch_detached, launch_shell_tool, normalize_external_launch_dir,
    normalize_terminal_tool_name, _retain_thread_until_finished, _retained_background_threads,
    _thread_name_summary,
)
from .hotkeys import (
    _foreground_pid, _HOTKEY_ENABLE_KEYS, _hotkey_hint, _hotkey_reserved_combos, _hotkey_table, _hotkey_text,
    _parse_hotkey,
    SHORTCUT_POLL_ACTIVE_MS, SHORTCUT_POLL_INACTIVE_MS, _ShortcutKeyHook, _toolbar_hotkey_tooltip,
    _TOOLBAR_HOTKEY_TOOLTIPS,
)
from .title_shortcuts import TitleShortcutBar
from .titlebar import TitlebarMixin
from .native_titlebar import NativeTitlebar, supported as native_titlebar_supported
from .preview import file_view_has_focus, is_typing_key, TYPING_GUARD_SECONDS
from .widgets import (
    _active_toasts, _build_te_icon, _pinned_tab_icon, _position_toasts, _refresh_menu_action_icons,
    ResizableSplitter, _set_action_icon, _set_tool_icon, show_toast,
)
from .updates import (
    _open_release_page, UPDATE_CHECK_DELAY_MS, UPDATE_CHECK_INTERVAL_S, UPDATE_RELEASES_PAGE,
    UpdateCheckWorker, _version_tuple, show_update_dialog,
)
from .workers import DiagnosticExportWorker, FolderSizeWorker, QuickFindWorker, OpenPathWorker
from .search import apply_runtime_performance_config, QuickFindResultsDialog, _search_cache, SearchDialog
from .fileops import (
    _confirm_file_preview, CopyConflictDialog, DirectoryCompareDialog, FileTaskPanel, _find_copy_conflicts,
    _plan_swap_filenames, _swap_filenames,
)
from .batch_rename import BatchRenameDialog
from .bookmarks import BookmarkDialog, BookmarkManager, BookmarkManagerDialog, _preserve_unreadable_file, is_builtin_bookmark
from .shellview import (
    _explorer_location_to_path, _ieb_keyboard_filter, _path_is_slow_for_shell, _shell_file_operation_window_open,
)
from .shell_warmup import ShellWarmup
from .netstatus import is_network_path
from .explorer_tab import FileExplorerTab
from .tabbar import (
    CustomMenuBar, CustomTabBar, DragDropTabWidget, _tab_display_labels, tab_group_runs, tab_is_available,
)
from .ai_mixin import AssistantMixin
from .settings import SettingsDialog
from .persistence import ConfigStore, SessionController
from .screenshot import ScreenshotController

if HAS_PYWIN:
    import win32con
    import win32gui


def _tab_git_branch(pane):
    """标签当前路径对应的 Git 分支；导航后尚未重新查询时返回空。"""
    branch_path, branch = getattr(pane, '_git_branch_info', ('', ''))
    return branch if branch and branch_path == getattr(pane, 'current_path', None) else ''


def _tab_target_available(path):
    """网络/慢速位置不在 UI 线程探测（断线时会卡住界面），直接打开，由标签内提示条报告结果。"""
    return _path_is_slow_for_shell(path) or is_network_path(path) or os.path.exists(path)


def _remove_tab_and_page(tab_widget, index):
    """标签控件只用占位页显示标签，真实内容在 content_stack；removeTab 不删除页面，
    不释放则每关闭/移动一个标签都会永久残留一个占位 QWidget。"""
    page = tab_widget.widget(index)
    tab_widget.removeTab(index)
    if page is not None:
        page.deleteLater()


def _request_live_tab_selection(window, tab, on_success):
    context = (
        getattr(tab, 'current_path', None),
        getattr(tab, '_snapshot_generation', 0),
        getattr(tab, '_navigation_request_id', None),
        getattr(tab, '_shell_navigation_generation', 0),
        getattr(tab, '_last_active_at', None),
    )

    def selected(paths):
        current = (
            getattr(tab, 'current_path', None),
            getattr(tab, '_snapshot_generation', 0),
            getattr(tab, '_navigation_request_id', None),
            getattr(tab, '_shell_navigation_generation', 0),
            getattr(tab, '_last_active_at', None),
        )
        if (window.get_active_pane() is not tab or getattr(tab, '_is_cleaning_up', False)
                or current != context):
            show_toast(window, tr("提示"), tr("标签或目录已更改，已取消操作"), level="warning")
            return
        on_success(paths)

    def failed(message):
        show_toast(window, tr("提示"), tr("无法读取选中项：{}").format(message), level="warning")

    if hasattr(tab, 'request_selected_paths'):
        tab.request_selected_paths(selected, failed)
    else:
        selected(tab._get_selected_paths())


class MainWindow(QMainWindow, TitlebarMixin, AssistantMixin):
    def _is_control_panel_path_for_monitor(self, path):
        """判断路径是否为控制面板或其子目录（供Explorer Monitor用）"""
        if not path:
            return False
        s = path.lower()
        if s.startswith('shell:controlpanelfolder'):
            return True
        if '::{26ee0668-a00a-44d7-9371-beb064c98683}' in s:
            return True
        if s.startswith('control panel') or s.startswith('control panel/') or s.startswith('control panel\\'):
            return True
        if 'control.exe' in s:
            return True
        if s.startswith('shell:::{26ee0668-a00a-44d7-9371-beb064c98683}'):
            return True
        if '/control panel/' in s or '\\control panel\\' in s:
            return True
        return False

    # 定义信号用于从服务器线程通知主线程打开新标签
    open_path_signal = pyqtSignal(str)

    def ensure_default_icons_on_bookmark_bar(self):
        """确保内置书签（此电脑/桌面/回收站/下载）始终在最左侧。"""
        bm = self.bookmark_manager
        from PyQt5.QtCore import QStandardPaths
        downloads_path = QStandardPaths.writableLocation(QStandardPaths.DownloadLocation)
        if not downloads_path or not os.path.exists(downloads_path):
            downloads_path = os.path.join(os.path.expanduser('~'), 'Downloads')
        if bm.ensure_builtin_bookmarks([
            ("computer", "🖥️", "此电脑", "shell:MyComputerFolder"),
            ("desktop", "🗔", "桌面", "shell:Desktop"),
            ("recycle", "🗑️", "回收站", "shell:RecycleBinFolder"),
            ("downloads", "⬇️", "下载", downloads_path),
        ]):
            bm.save_bookmarks()

    def _group_palette(self):
        return [
            "#E57373", "#64B5F6", "#81C784", "#FFB74D", "#BA68C8",
            "#4DB6AC", "#F06292", "#7986CB", "#AED581", "#FFD54F",
        ]

    def _is_group_separator_node(self, node):
        return bool(isinstance(node, dict) and node.get('type') == 'url' and node.get('is_group_separator'))

    def _compute_effective_group_colors(self, children):
        """按“分组在右，成员在左”的规则计算每个顶层书签的有效分组色。"""
        node_colors = {}
        if not isinstance(children, list):
            return node_colors
        current_color = None
        for node in reversed(children):
            if not isinstance(node, dict):
                continue
            node_id = node.get('id')
            if self._is_group_separator_node(node):
                current_color = node.get('group_color') or "#64B5F6"
                if node_id:
                    node_colors[node_id] = current_color
            elif current_color and node_id:
                node_colors[node_id] = current_color
        return node_colors

    def _pick_next_group_color(self, children):
        palette = self._group_palette()
        used = set()
        for node in children or []:
            if self._is_group_separator_node(node):
                c = str(node.get('group_color', '')).strip()
                if c:
                    used.add(c)
        for c in palette:
            if c not in used:
                return c
        return palette[len(used) % len(palette)]

    def _pick_next_tab_group_color(self, tab_widget):
        palette = self._group_palette()
        cs = self._content_stack_for(tab_widget)
        used = set()
        if cs is not None:
            for i in range(cs.count()):
                tab = cs.widget(i)
                if tab is None:
                    continue
                if bool(getattr(tab, 'is_pinned', False)):
                    continue
                c = str(getattr(tab, 'bookmark_group_color', '') or '').strip()
                if c:
                    used.add(c)
        for c in palette:
            if c not in used:
                return c
        return palette[len(used) % len(palette)]

    def _apply_tab_grouping_for_pane(self, tab_widget):
        """按标签自身 bookmark_group_color 刷新分组视觉（固定标签不参与分组）。"""
        if tab_widget is None:
            return
        cs = self._content_stack_for(tab_widget)
        if cs is None:
            return
        for i in range(cs.count()):
            tab = cs.widget(i)
            if tab is None:
                continue
            if bool(getattr(tab, 'is_pinned', False)):
                tab.bookmark_group_color = ""
                tab.tab_group_separator_after = False
                tab.tab_group_separator_color = ""
                tab.tab_group_separator_name = ""
                self._apply_tab_group_color(tab_widget, i, tab)
                continue
            # 新策略下不再使用边界元数据，统一清空，分组仅由连续同色决定。
            tab.tab_group_separator_after = False
            tab.tab_group_separator_color = ""
            tab.tab_group_separator_name = ""
            tab.bookmark_group_color = str(getattr(tab, 'bookmark_group_color', '') or '').strip()
            self._apply_tab_group_color(tab_widget, i, tab)
        bar = tab_widget.tabBar()
        if hasattr(bar, 'refresh_group_decorations'):
            bar.refresh_group_decorations()

    def insert_tab_group_marker(self, side='right'):
        """F4 分组切换：创建/取消“当前标签及其左侧连续同色（或未分组）标签”的分组。"""
        tw = self.get_active_group_tabwidget()
        cs = self._content_stack_for(tw)
        if tw is None or cs is None or tw.count() <= 0:
            debug_print("[TabGroup] Insert failed: no active tab group")
            show_toast(self, tr("提示"), tr("请先选择一个标签页后再插入分组"), level="warning")
            return False

        cur = tw.currentIndex()
        if cur < 0 or cur >= cs.count():
            debug_print(f"[TabGroup] Insert failed: invalid current index={cur}, tab_count={cs.count()}")
            show_toast(self, tr("提示"), tr("请先选择一个标签页后再插入分组"), level="warning")
            return False

        current_tab = cs.widget(cur)
        if current_tab is None:
            show_toast(self, tr("提示"), tr("请先选择一个标签页后再插入分组"), level="warning")
            return False
        if bool(getattr(current_tab, 'is_pinned', False)):
            debug_print(f"[TabGroup] Insert skipped: current pinned index={cur}")
            show_toast(self, tr("提示"), tr("固定标签不参与分组"), level="warning")
            return False

        cur_color = str(getattr(current_tab, 'bookmark_group_color', '') or '').strip()
        affected_tabs = []
        if cur_color:
            # 取消分组：仅影响当前标签，不连带左侧同色标签
            t = cs.widget(cur)
            if t is not None and not bool(getattr(t, 'is_pinned', False)):
                t.bookmark_group_color = ""
                t.tab_group_separator_after = False
                t.tab_group_separator_color = ""
                t.tab_group_separator_name = ""
                affected_tabs.append(t)
            created = False
        else:
            # 创建分组：影响当前标签及其左侧连续未分组标签
            start = cur
            while start - 1 >= 0:
                left_tab = cs.widget(start - 1)
                if left_tab is None or bool(getattr(left_tab, 'is_pinned', False)):
                    break
                left_color = str(getattr(left_tab, 'bookmark_group_color', '') or '').strip()
                if left_color:
                    break
                start -= 1
            color = self._pick_next_tab_group_color(tw)
            for i in range(start, cur + 1):
                t = cs.widget(i)
                if t is None or bool(getattr(t, 'is_pinned', False)):
                    continue
                t.bookmark_group_color = color
                t.tab_group_separator_after = False
                t.tab_group_separator_color = ""
                t.tab_group_separator_name = ""
                affected_tabs.append(t)
            created = True

        self._apply_tab_grouping_for_pane(tw)
        moved_ungrouped = 0
        if not created and affected_tabs:
            moved_ungrouped = self._move_ungrouped_tabs_before_existing_ungrouped(tw, affected_tabs)
        self.save_pinned_tabs()
        self._schedule_session_snapshot()

        if not created:
            debug_print(
                f"[TabGroup] Removed group: pane={'right' if tw is getattr(self, 'split_tab_widget', None) else 'left'}, "
                f"current={cur}, color={cur_color}, moved_ungrouped={moved_ungrouped}"
            )
            show_toast(self, tr("分组已取消"), tr("当前标签已取消分组"), level="info")
        else:
            debug_print(
                f"[TabGroup] Created group: pane={'right' if tw is getattr(self, 'split_tab_widget', None) else 'left'}, "
                f"current={cur}, color={color}"
            )
            show_toast(self, tr("分组已插入"), tr("当前标签及其左侧已创建分组"), level="info")
        return True

    def _get_bookmark_bar_children(self):
        tree = self.bookmark_manager.get_tree()
        bar = tree.get('bookmark_bar') if isinstance(tree, dict) else None
        children = bar.get('children') if isinstance(bar, dict) else None
        return children if isinstance(children, list) else None

    def _find_top_level_anchor_by_descendant_id(self, bookmark_id, children):
        """根据任意层级节点 ID，找到其所在的顶层书签栏节点（用于分组插入锚点）。"""
        if not bookmark_id or not isinstance(children, list):
            return None

        def _contains_id(node, target_id):
            if not isinstance(node, dict):
                return False
            if node.get('id') == target_id:
                return True
            for child in node.get('children', []) or []:
                if _contains_id(child, target_id):
                    return True
            return False

        for top_node in children:
            if _contains_id(top_node, bookmark_id):
                return top_node
        return None

    def _find_bookmark_anchor_from_path(self, current_path, children):
        """按路径递归匹配书签，返回(顶层锚点节点, 命中的URL节点)。"""
        if not current_path or not isinstance(children, list):
            return None, None

        target_key = self._normalize_path_for_compare(current_path)
        if not target_key:
            return None, None

        def _match_url_node(node):
            if not (isinstance(node, dict) and node.get('type') == 'url'):
                return None
            if self._is_group_separator_node(node):
                return None
            url_key = self._normalize_bookmark_url_for_compare(node.get('url', ''))
            if url_key and url_key == target_key:
                return node
            return None

        def _walk(node):
            direct = _match_url_node(node)
            if direct is not None:
                return direct
            if not isinstance(node, dict):
                return None
            for child in node.get('children', []) or []:
                found = _walk(child)
                if found is not None:
                    return found
            return None

        for top_node in children:
            found = _walk(top_node)
            if found is not None:
                return top_node, found
        return None, None

    def _find_bookmark_node_by_id(self, bookmark_id):
        if not bookmark_id:
            return None
        tree = self.bookmark_manager.get_tree()

        def _walk(node):
            if not isinstance(node, dict):
                return None
            if node.get('id') == bookmark_id:
                return node
            for child in node.get('children', []) or []:
                found = _walk(child)
                if found is not None:
                    return found
            return None

        for root in (tree or {}).values():
            found = _walk(root)
            if found is not None:
                return found
        return None

    def _find_top_level_bookmark_info(self, bookmark_id):
        children = self._get_bookmark_bar_children()
        if not children:
            return None, -1, None
        for idx, node in enumerate(children):
            if isinstance(node, dict) and node.get('id') == bookmark_id:
                return children, idx, node
        return children, -1, None

    def _group_member_indices(self, children, separator_index):
        members = []
        if not isinstance(children, list) or separator_index < 0 or separator_index >= len(children):
            return members
        for i in range(separator_index - 1, -1, -1):
            node = children[i]
            if self._is_group_separator_node(node):
                break
            members.append(i)
        return members

    def _count_group_member_map(self, children):
        member_map = {}
        if not isinstance(children, list):
            return member_map
        for i, node in enumerate(children):
            if self._is_group_separator_node(node):
                member_map[node.get('id')] = len(self._group_member_indices(children, i))
        return member_map

    def _count_open_tabs_by_group_color(self):
        color_count = {}

        def _collect(cs):
            if cs is None:
                return
            for i in range(cs.count()):
                tab = cs.widget(i)
                color = str(getattr(tab, 'bookmark_group_color', '') or '').strip().lower()
                if color:
                    color_count[color] = color_count.get(color, 0) + 1

        _collect(getattr(self, 'content_stack', None))
        _collect(getattr(self, 'split_content_stack', None))
        return color_count

    def _close_tabs_matching_group_color(self, group_color, invert=False):
        """按组色批量关标签。invert=False 关闭同组；invert=True 关闭非同组。"""
        color = str(group_color or '').strip().lower()
        if not color:
            return 0

        left_indices = []
        right_indices = []
        for i in range(self.content_stack.count()):
            tab = self.content_stack.widget(i)
            tab_color = str(getattr(tab, 'bookmark_group_color', '') or '').strip().lower()
            matched = (tab_color == color)
            if (matched and not invert) or ((not matched) and invert):
                left_indices.append(i)
        if getattr(self, 'split_content_stack', None) is not None:
            for i in range(self.split_content_stack.count()):
                tab = self.split_content_stack.widget(i)
                tab_color = str(getattr(tab, 'bookmark_group_color', '') or '').strip().lower()
                matched = (tab_color == color)
                if (matched and not invert) or ((not matched) and invert):
                    right_indices.append(i)

        total = len(left_indices) + len(right_indices)
        if total <= 0:
            return 0

        # 防止把左侧主组全部关闭导致程序直接退出。
        if len(left_indices) >= self.tab_widget.count():
            self.add_new_tab()

        closed = 0
        for i in sorted(right_indices, reverse=True):
            if i < self.split_tab_widget.count():
                self.close_tab(i, target_tabwidget=self.split_tab_widget)
                closed += 1
        for i in sorted(left_indices, reverse=True):
            if i < self.tab_widget.count():
                self.close_tab(i, target_tabwidget=self.tab_widget)
                closed += 1
        return closed

    def _resolve_group_node(self, bookmark_id):
        node = self._find_bookmark_node_by_id(bookmark_id)
        if self._is_group_separator_node(node):
            return node
        return None

    def rename_group_bookmark(self, bookmark_id):
        node = self._resolve_group_node(bookmark_id)
        if node is None:
            return False
        old_name = str(node.get('name', '') or tr("插入分组"))
        text, ok = QInputDialog.getText(self, tr("分组名称"), tr("请输入分组名称："), text=old_name)
        if not ok:
            return False
        new_name = str(text or '').strip()
        if not new_name:
            return False
        node['name'] = new_name
        self.bookmark_manager.save_bookmarks()
        self.populate_bookmark_bar_menu()
        show_toast(self, tr("分组已重命名"), tr("已重命名为：{}").format(new_name), level="info")
        return True

    def toggle_group_collapsed(self, bookmark_id):
        children, idx, node = self._find_top_level_bookmark_info(bookmark_id)
        if node is None or not self._is_group_separator_node(node):
            return False
        collapsed = bool(node.get('group_collapsed', False))
        node['group_collapsed'] = not collapsed
        self.bookmark_manager.save_bookmarks()
        self.populate_bookmark_bar_menu()
        show_toast(
            self,
            tr("提示"),
            tr("该分组目前已展开") if collapsed else tr("该分组目前已折叠"),
            level="info"
        )
        return True

    def close_group_tabs(self, bookmark_id):
        children, idx, node = self._find_top_level_bookmark_info(bookmark_id)
        if node is None or not self._is_group_separator_node(node):
            return False
        group_color = str(node.get('group_color', '') or '').strip().lower()
        if not group_color:
            show_toast(self, tr("提示"), tr("没有已打开的该分组标签页"), level="info")
            return False

        closed = self._close_tabs_matching_group_color(group_color, invert=False)
        if closed <= 0:
            show_toast(self, tr("提示"), tr("没有已打开的该分组标签页"), level="info")
            return False

        show_toast(self, tr("已关闭分组标签页"), tr("已关闭 {} 个标签页").format(closed), level="info")
        return True

    def keep_only_current_group_tabs(self, bookmark_id):
        children, idx, node = self._find_top_level_bookmark_info(bookmark_id)
        if node is None or not self._is_group_separator_node(node):
            return False
        group_color = str(node.get('group_color', '') or '').strip().lower()
        if not group_color:
            show_toast(self, tr("提示"), tr("没有已打开的该分组标签页"), level="info")
            return False
        closed = self._close_tabs_matching_group_color(group_color, invert=True)
        show_toast(self, tr("已保留当前分组"), tr("已关闭其它分组 {} 个标签页").format(closed), level="info")
        return True

    def _find_bookmark_bar_anchor(self):
        """返回用于插入分组的锚点书签：优先最后一次交互书签，其次当前路径匹配书签。"""
        tree = self.bookmark_manager.get_tree()
        bar = tree.get('bookmark_bar') if isinstance(tree, dict) else None
        children = bar.get('children') if isinstance(bar, dict) else None
        if not isinstance(children, list) or not children:
            debug_print("[GroupInsert] Anchor resolve failed: bookmark_bar children empty")
            return None

        last_id = getattr(self, '_last_bookmark_node_id', None)
        if last_id:
            anchor = self._find_top_level_anchor_by_descendant_id(last_id, children)
            if anchor is not None:
                debug_print(
                    f"[GroupInsert] Anchor from last bookmark id={last_id}, top='{anchor.get('name', '')}'"
                )
                return anchor

        current_tab = self.get_active_pane()
        current_path = str(getattr(current_tab, 'current_path', '') or '') if current_tab else ''
        if current_path:
            anchor, matched = self._find_bookmark_anchor_from_path(current_path, children)
            if anchor is not None:
                matched_id = matched.get('id') if isinstance(matched, dict) else None
                if matched_id:
                    self._last_bookmark_node_id = matched_id
                debug_print(
                    f"[GroupInsert] Anchor from current tab path='{current_path}', "
                    f"matched_id={matched_id}, top='{anchor.get('name', '')}'"
                )
                return anchor

        debug_print(
            f"[GroupInsert] Anchor resolve failed: last_id={last_id}, "
            f"current_path='{current_path}'"
        )
        return None

    def _normalize_bookmark_url_for_compare(self, url):
        """将书签 URL 归一化为可与 current_path 比较的键。"""
        from urllib.parse import unquote
        u = str(url or '').strip()
        if not u:
            return ""
        try:
            if u.startswith('file:'):
                if u.startswith('file://///'):
                    local_path = '\\\\' + unquote(u[10:]).replace('/', '\\')
                elif u.startswith('file:////'):
                    local_path = '\\\\' + unquote(u[9:]).replace('/', '\\')
                elif u.startswith('file:///'):
                    local_path = unquote(u[8:])
                    if os.name == 'nt' and local_path.startswith('/'):
                        local_path = local_path[1:]
                    local_path = local_path.replace('/', '\\')
                else:
                    local_path = '\\\\' + unquote(u[7:]).replace('/', '\\')
                return self._normalize_path_for_compare(local_path)
            if u.startswith('shell:'):
                return self._normalize_path_for_compare(u)
            if os.path.isabs(u):
                return self._normalize_path_for_compare(u)
        except Exception:
            pass
        return self._normalize_path_for_compare(u)

    def insert_group_bookmark(self, side='right'):
        """兼容旧入口：改为操作当前标签分组，不再依赖书签。"""
        return self.insert_tab_group_marker()

    def show_insert_group_menu(self):
        # 入口简化：仅保留默认分组动作，不再弹出左右选项。
        self.insert_tab_group_marker()

    def _get_tab_group_icon(self, color_hex, separator=False):
        """为标签分组生成小色块图标（separator 使用不同形状）。"""
        from PyQt5.QtCore import QPoint
        from PyQt5.QtGui import QPixmap, QPainter, QColor, QIcon
        key = (str(color_hex or '').lower(), bool(separator))
        cache = getattr(self, '_tab_group_icon_cache', None)
        if cache is None:
            cache = {}
            self._tab_group_icon_cache = cache
        if key in cache:
            return cache[key]

        pix = QPixmap(10, 10)
        pix.fill(Qt.transparent)
        p = QPainter(pix)
        p.setRenderHint(QPainter.Antialiasing, True)
        p.setPen(Qt.NoPen)
        c = QColor(key[0] if key[0] else '#64B5F6')
        p.setBrush(c)
        if separator:
            # 分隔符：菱形，和普通成员点做区分
            pts = [
                QPoint(5, 1),
                QPoint(9, 5),
                QPoint(5, 9),
                QPoint(1, 5),
            ]
            p.drawPolygon(*pts)
        else:
            # 成员：圆点
            p.drawEllipse(1, 1, 8, 8)
        p.end()
        icon = QIcon(pix)
        cache[key] = icon
        return icon

    def _apply_tab_group_color(self, tab_widget, index, tab_obj=None):
        if tab_widget is None or index < 0:
            return
        tab_ref = tab_obj
        if tab_ref is None:
            try:
                cs = self._content_stack_for(tab_widget)
                if cs is not None and index < cs.count():
                    tab_ref = cs.widget(index)
            except Exception:
                tab_ref = None
        from PyQt5.QtGui import QColor
        tab_widget.tabBar().setTabTextColor(index, QColor())
        tab_widget.setTabIcon(index, _pinned_tab_icon() if getattr(tab_ref, 'is_pinned', False) else QIcon())
        try:
            tab_widget.tabBar().update()
        except Exception:
            pass

    def apply_tab_group_markers_config(self):
        """根据配置刷新标签分组视觉标记（左右标签组）。"""
        self._apply_tab_grouping_for_pane(self.tab_widget)
        self._apply_tab_grouping_for_pane(getattr(self, 'split_tab_widget', None))

    def apply_multi_row_tabs_config(self):
        enabled = bool(self.config.get('multi_row_tabs', False))
        for tabs in (self.tab_widget, self.split_tab_widget):
            tabs.tabBar().set_multi_row(enabled)
        self._update_tab_bar_height()

    def _update_tab_bar_height(self):
        height = self._single_tab_bar_height
        if self.config.get('multi_row_tabs', False):
            bars = [self.tab_widget.tabBar()]
            if self._split_active:
                bars.append(self.split_tab_widget.tabBar())
            height = max([height] + [bar._row_height for bar in bars])
        self._tab_bar_container.setFixedHeight(height)
        right_container = getattr(self, '_right_tab_bar_container', None)
        if right_container is not None:
            right_container.setFixedHeight(height)
        self.tab_widget.setMaximumHeight(height)
        self.split_tab_widget.setMaximumHeight(height)

    def tabbar_mouse_double_click(self, event):
        tabbar = self.tab_widget.tabBar()
        pos = event.pos()
        # 判断是否点在tab右侧空白区（包括tabbar宽度范围内和超出tab的区域）
        if tabbar.tabAt(pos) == -1 or pos.x() > tabbar.tabRect(tabbar.count() - 1).right():
            self.add_new_tab()
    
    def get_tab_widget(self, index):
        """获取指定索引的实际标签页内容（从content_stack）"""
        if hasattr(self, 'content_stack') and index >= 0 and index < self.content_stack.count():
            return self.content_stack.widget(index)
        return self.tab_widget.widget(index)
    
    def get_current_tab_widget(self):
        """获取当前标签页的实际内容（从content_stack）"""
        current_index = self.tab_widget.currentIndex()
        return self.get_tab_widget(current_index)

    def _resolve_group(self, target_tabwidget):
        """根据目标标签控件返回 (tab_widget, content_stack, is_right)。默认左侧主组。"""
        if target_tabwidget is not None and target_tabwidget is getattr(self, 'split_tab_widget', None):
            return self.split_tab_widget, self.split_content_stack, True
        return self.tab_widget, self.content_stack, False

    def _content_stack_for(self, target_tabwidget):
        """返回目标标签组对应的 content_stack。"""
        _tw, cs, _is_right = self._resolve_group(target_tabwidget)
        return cs

    def _all_groups(self):
        """返回当前存在的所有标签组 (tab_widget, content_stack) 列表（左侧主组 + 右侧分屏组）。"""
        groups = [(self.tab_widget, self.content_stack)]
        stw = getattr(self, 'split_tab_widget', None)
        scs = getattr(self, 'split_content_stack', None)
        if stw is not None and scs is not None:
            groups.append((stw, scs))
        return groups

    def _pane_group_hit_test(self, gpos):
        """判断全局坐标 gpos 落在哪个标签组，用于跨组拖拽落点。

        以各组内容区(content_stack)的水平范围界定归属：命中内容区 → (tab_widget, -1) 追加；
        命中内容区正上方的标签栏/书签栏行 → (tab_widget, 插入索引)。分屏激活时右侧组优先，
        未命中 → (None, None)。用内容区宽度界定标签栏归属，不依赖窄窄的 tabBar 实际宽度，命中更宽松。"""
        from PyQt5.QtCore import QPoint, QRect
        groups = []
        if getattr(self, '_split_active', False):
            stw = getattr(self, 'split_tab_widget', None)
            scs = getattr(self, 'split_content_stack', None)
            if stw is not None and scs is not None:
                groups.append((stw, scs))
        groups.append((self.tab_widget, self.content_stack))
        for tw, cs in groups:
            try:
                if cs is None or not cs.isVisible():
                    continue
                cs_tl = cs.mapToGlobal(QPoint(0, 0))
                cs_rect = QRect(cs_tl, cs.size())
                # 内容区：追加到末尾
                if cs_rect.contains(gpos):
                    return tw, -1
                # 内容区正上方（标签栏/书签栏行）：按该组内容的水平范围归属，使拖放命中更容易
                if cs_rect.left() <= gpos.x() <= cs_rect.right() and gpos.y() < cs_rect.top():
                    insert_idx = self._tabbar_insert_index_from_global(tw, gpos)
                    return tw, insert_idx
            except Exception:
                continue
        return None, None

    def _tabbar_insert_index_from_global(self, tab_widget, gpos):
        """根据全局坐标计算标签栏插入槽位（0..count）。

        命中标签左半返回该标签索引（插到其前），命中右半返回索引+1（插到其后）。"""
        if tab_widget is None:
            return -1
        bar = tab_widget.tabBar() if hasattr(tab_widget, 'tabBar') else None
        if bar is None:
            return -1
        count = bar.count()
        if count <= 0:
            return 0
        local = bar.mapFromGlobal(gpos)
        if getattr(bar, '_multi_row', False):
            slot = bar.row_insert_index(local)
            while slot < count and not tab_is_available(bar, slot):
                slot += 1
            return slot
        idx = bar.tabAt(local)
        if idx < 0:
            first_rect = bar.tabRect(0)
            last_rect = bar.tabRect(count - 1)
            if first_rect.isValid() and local.x() <= first_rect.left():
                return 0
            if last_rect.isValid() and local.x() >= last_rect.right():
                return count
            return count
        rect = bar.tabRect(idx)
        if not rect.isValid():
            return min(max(idx, 0), count)
        slot = idx if local.x() < rect.center().x() else idx + 1
        # 落在折叠分组的组首之后时，插到整个折叠组后面
        while slot < count and hasattr(bar, 'isTabVisible') and not tab_is_available(bar, slot):
            slot += 1
        return slot

    def _normalize_drop_insert_index(self, tab_widget, raw_index):
        if tab_widget is None:
            return -1
        count = tab_widget.count()
        try:
            idx = int(raw_index)
        except Exception:
            idx = -1
        if idx < 0 or idx > count:
            return count
        return idx

    def _update_drag_insert_indicators(self, dest_tabwidget, dest_index):
        for tw, _cs in self._all_groups():
            bar = tw.tabBar() if tw is not None else None
            if bar is None:
                continue
            if tw is dest_tabwidget and hasattr(bar, 'set_drop_insert_indicator'):
                idx = self._normalize_drop_insert_index(tw, dest_index)
                bar.set_drop_insert_indicator(idx)
            elif hasattr(bar, 'clear_drop_insert_indicator'):
                bar.clear_drop_insert_indicator()

    def _clear_drag_insert_indicators(self):
        for tw, _cs in self._all_groups():
            bar = tw.tabBar() if tw is not None else None
            if bar is not None and hasattr(bar, 'clear_drop_insert_indicator'):
                bar.clear_drop_insert_indicator()

    def _get_tab_group_ranges_for_drag(self, tab_widget):
        """返回可拖拽分组块区间列表（start, end）。

        新策略：连续同色标签为一组；未分组标签按单个块处理。"""
        cs = self._content_stack_for(tab_widget)
        if cs is None:
            return []

        ranges = []
        i = 0
        while i < cs.count():
            tab = cs.widget(i)
            if tab is None or bool(getattr(tab, 'is_pinned', False)):
                i += 1
                continue
            color = str(getattr(tab, 'bookmark_group_color', '') or '').strip()
            if not color:
                ranges.append((i, i))
                i += 1
                continue
            end = i
            while end + 1 < cs.count():
                nxt = cs.widget(end + 1)
                if nxt is None or bool(getattr(nxt, 'is_pinned', False)):
                    break
                nxt_color = str(getattr(nxt, 'bookmark_group_color', '') or '').strip()
                if nxt_color != color:
                    break
                end += 1
            ranges.append((i, end))
            i = end + 1
        return ranges

    def _get_tab_group_block_for_drag(self, tab_widget, index):
        """根据任意索引返回可拖拽区块；有组色时返回连续同色块，否则返回单标签块。"""
        cs = self._content_stack_for(tab_widget)
        if cs is None or index < 0 or index >= cs.count():
            return None
        tab = cs.widget(index)
        if tab is None or bool(getattr(tab, 'is_pinned', False)):
            return None
        color = str(getattr(tab, 'bookmark_group_color', '') or '').strip()
        if not color:
            return (index, index)
        start = index
        while start - 1 >= 0:
            left = cs.widget(start - 1)
            if left is None or bool(getattr(left, 'is_pinned', False)):
                break
            if str(getattr(left, 'bookmark_group_color', '') or '').strip() != color:
                break
            start -= 1
        end = index
        while end + 1 < cs.count():
            right = cs.widget(end + 1)
            if right is None or bool(getattr(right, 'is_pinned', False)):
                break
            if str(getattr(right, 'bookmark_group_color', '') or '').strip() != color:
                break
            end += 1
        return (start, end)

    def _apply_right_neighbor_grouping_for_moved_tabs(self, tab_widget, moved_tabs):
        """拖动落位后，以新位置右侧相邻标签为准更新被拖动标签的分组。"""
        tw, cs, _is_right = self._resolve_group(tab_widget)
        if tw is None or cs is None or not moved_tabs:
            return

        tabs = [t for t in moved_tabs if t is not None and not bool(getattr(t, 'is_pinned', False))]
        if not tabs:
            return

        first_idx = cs.indexOf(tabs[0])
        if first_idx < 0:
            return

        right_idx = first_idx + len(tabs)
        target_color = ""
        target_name, target_collapsed = "", False
        if 0 <= right_idx < cs.count():
            right_tab = cs.widget(right_idx)
            if right_tab is not None and not bool(getattr(right_tab, 'is_pinned', False)):
                target_color = str(getattr(right_tab, 'bookmark_group_color', '') or '').strip()
                target_name = str(getattr(right_tab, 'tab_group_name', '') or '')
                target_collapsed = bool(getattr(right_tab, 'tab_group_collapsed', False))

        for t in tabs:
            t.bookmark_group_color = target_color
            t.tab_group_name = target_name if target_color else ""
            t.tab_group_collapsed = target_collapsed if target_color else False
            t.tab_group_separator_after = False
            t.tab_group_separator_color = ""
            t.tab_group_separator_name = ""

        self._apply_tab_grouping_for_pane(tw)

    def _split_group_color_after_insertion_if_needed(self, tab_widget, insert_start, insert_len):
        """当插入位置把同色分组切开时，将右半段改为新颜色，形成两个不同分组。"""
        tw, cs, _is_right = self._resolve_group(tab_widget)
        if tw is None or cs is None:
            return False
        if insert_start is None or insert_len is None:
            return False
        insert_start = int(insert_start)
        insert_len = int(insert_len)
        if insert_len <= 0:
            return False

        left_idx = insert_start - 1
        right_idx = insert_start + insert_len
        if left_idx < 0 or right_idx >= cs.count():
            return False

        left_tab = cs.widget(left_idx)
        right_tab = cs.widget(right_idx)
        if left_tab is None or right_tab is None:
            return False
        if bool(getattr(left_tab, 'is_pinned', False)) or bool(getattr(right_tab, 'is_pinned', False)):
            return False

        split_color = str(getattr(left_tab, 'bookmark_group_color', '') or '').strip()
        right_color = str(getattr(right_tab, 'bookmark_group_color', '') or '').strip()
        if not split_color or right_color != split_color:
            return False

        new_color = self._pick_next_tab_group_color(tw)
        if new_color == split_color:
            palette = self._group_palette()
            for cand in palette:
                if cand != split_color:
                    new_color = cand
                    break
        if not new_color or new_color == split_color:
            return False

        changed = 0
        idx = right_idx
        while idx < cs.count():
            tab = cs.widget(idx)
            if tab is None or bool(getattr(tab, 'is_pinned', False)):
                break
            color = str(getattr(tab, 'bookmark_group_color', '') or '').strip()
            if color != split_color:
                break
            tab.bookmark_group_color = new_color
            tab.tab_group_separator_after = False
            tab.tab_group_separator_color = ""
            tab.tab_group_separator_name = ""
            changed += 1
            idx += 1

        return changed > 0

    def _move_ungrouped_tabs_before_existing_ungrouped(self, tab_widget, candidate_tabs):
        """将候选中的非固定且无分组色标签移到“现有非分组标签”左侧，保持相对顺序。

        若当前顺序已满足，或不存在可对齐的现有非分组标签，则不执行移动。"""
        tw, cs, _is_right = self._resolve_group(tab_widget)
        if tw is None or cs is None or not candidate_tabs:
            return 0

        candidate_set = {tab for tab in candidate_tabs if tab is not None}
        if not candidate_set:
            return 0

        all_tabs = []
        for i in range(cs.count()):
            w = cs.widget(i)
            if w is not None:
                all_tabs.append(w)

        move_tabs = []
        for w in all_tabs:
            if (w in candidate_set and
                    not bool(getattr(w, 'is_pinned', False)) and
                    not str(getattr(w, 'bookmark_group_color', '') or '').strip()):
                move_tabs.append(w)

        if not move_tabs:
            return 0

        move_set = set(move_tabs)

        # 目标插入点：当前列表中“非候选的首个非分组标签”位置。
        first_existing_ungrouped_idx = -1
        for i, w in enumerate(all_tabs):
            if w in move_set:
                continue
            if bool(getattr(w, 'is_pinned', False)):
                continue
            if not str(getattr(w, 'bookmark_group_color', '') or '').strip():
                first_existing_ungrouped_idx = i
                break

        keep_tabs = [w for w in all_tabs if w not in move_set]
        if first_existing_ungrouped_idx < 0:
            # 尚无未分组区域：把本次取消得到的未分组块放到最右侧，形成未分组区域。
            insert_pos = len(keep_tabs)
        else:
            insert_pos = 0
            for w in all_tabs[:first_existing_ungrouped_idx]:
                if w not in move_set:
                    insert_pos += 1

        current_idx = tw.currentIndex()
        current_tab = cs.widget(current_idx) if current_idx >= 0 else None
        new_tabs = keep_tabs[:insert_pos] + move_tabs + keep_tabs[insert_pos:]

        # 顺序无变化则不动作。
        if len(new_tabs) == len(all_tabs) and all(a is b for a, b in zip(new_tabs, all_tabs)):
            return 0

        tw.clear()
        while cs.count() > 0:
            w = cs.widget(0)
            cs.removeWidget(w)

        for w in new_tabs:
            tw.addTab(QWidget(), "")
            cs.addWidget(w)
            try:
                w.update_tab_title()
            except Exception:
                pass

        if current_tab is not None:
            new_idx = cs.indexOf(current_tab)
            if new_idx >= 0:
                tw.setCurrentIndex(new_idx)

        self._apply_tab_grouping_for_pane(tw)
        return len(move_tabs)

    def _clear_tab_group_separator_metadata(self, tabs):
        """将拖动块中的分组边界降级为普通成员，落位后按新位置边界重新归组。"""
        for tab in tabs or []:
            if tab is None:
                continue
            tab.tab_group_separator_after = False
            tab.tab_group_separator_color = ""
            tab.tab_group_separator_name = ""

    def reorder_tab_group_within_group(self, tab_widget, block, dest_index, anchor_widget=None):
        """同组内整块移动标签分组（右键拖拽）。"""
        tw, cs, _is_right = self._resolve_group(tab_widget)
        if tw is None or cs is None or not block or len(block) != 2:
            return False
        start, end = int(block[0]), int(block[1])
        if start < 0 or end >= cs.count() or start > end:
            return False
        if start <= int(dest_index) <= end + 1:
            return False

        moving = []
        for i in range(start, end + 1):
            w = cs.widget(i)
            if w is None or bool(getattr(w, 'is_pinned', False)):
                return False
            moving.append(w)

        for i in range(end, start - 1, -1):
            w = cs.widget(i)
            cs.removeWidget(w)
            _remove_tab_and_page(tw, i)

        # 整组拖动时，原分组边界随块移动后应视为普通成员，避免在新位置重建旧边界。
        self._clear_tab_group_separator_metadata(moving)

        if dest_index is None:
            dest_index = tw.count()
        if dest_index > end:
            dest_index -= len(moving)
        dest_index = max(0, min(int(dest_index), tw.count()))

        pinned_count = 0
        for i in range(cs.count()):
            w = cs.widget(i)
            if w is not None and bool(getattr(w, 'is_pinned', False)):
                pinned_count += 1
        dest_index = max(dest_index, pinned_count)

        for offset, w in enumerate(moving):
            insert_at = dest_index + offset
            cs.insertWidget(insert_at, w)
            tw.insertTab(insert_at, QWidget(), "")
            try:
                w.update_tab_title()
            except Exception:
                pass

        # 整组拖动保持原分组颜色，不受目标位置分组颜色影响。
        self._split_group_color_after_insertion_if_needed(tw, dest_index, len(moving))

        new_current = dest_index
        if anchor_widget in moving:
            new_current = dest_index + moving.index(anchor_widget)
        tw.setCurrentIndex(new_current)

        self._apply_tab_grouping_for_pane(tw)
        self.save_pinned_tabs()
        self._schedule_session_snapshot()
        return True

    def move_tab_group_across_groups(self, source_tabwidget, block, anchor_widget, dest_tabwidget, dest_index):
        """跨组整块移动标签分组（右键拖拽）。"""
        src_tw, src_cs, src_is_right = self._resolve_group(source_tabwidget)
        dst_tw, dst_cs, dst_is_right = self._resolve_group(dest_tabwidget)
        if src_tw is dst_tw or src_cs is None or dst_cs is None:
            return False
        if not block or len(block) != 2:
            return False

        start, end = int(block[0]), int(block[1])
        if start < 0 or end >= src_cs.count() or start > end:
            return False

        moving = []
        for i in range(start, end + 1):
            w = src_cs.widget(i)
            if w is None or bool(getattr(w, 'is_pinned', False)):
                return False
            moving.append(w)
        block_len = len(moving)
        if block_len <= 0:
            return False

        if not src_is_right and (src_tw.count() - block_len) < 1:
            show_toast(self, tr("拖拽标签"), tr("左侧至少需要保留一个标签页。"), level="warning", duration=2000)
            return False

        dst_count = dst_tw.count()
        if dest_index is None or dest_index < 0 or dest_index > dst_count:
            dest_index = dst_count

        dst_pinned_count = 0
        for i in range(dst_cs.count()):
            w = dst_cs.widget(i)
            if w is not None and bool(getattr(w, 'is_pinned', False)):
                dst_pinned_count += 1
        dest_index = max(int(dest_index), dst_pinned_count)
        dest_index = min(dest_index, dst_tw.count())

        for i in range(end, start - 1, -1):
            w = src_cs.widget(i)
            src_cs.removeWidget(w)
            _remove_tab_and_page(src_tw, i)

        # 整组跨组拖动同样不保留原边界，整组保持原颜色插入。
        self._clear_tab_group_separator_metadata(moving)

        for offset, w in enumerate(moving):
            insert_at = dest_index + offset
            dst_cs.insertWidget(insert_at, w)
            dst_tw.insertTab(insert_at, QWidget(), "")
            try:
                w.update_tab_title()
            except Exception:
                pass

        # 整组拖动保持原分组颜色，不受目标位置分组颜色影响。
        self._split_group_color_after_insertion_if_needed(dst_tw, dest_index, len(moving))

        new_current = dest_index
        if anchor_widget in moving:
            new_current = dest_index + moving.index(anchor_widget)
        dst_tw.setCurrentIndex(new_current)
        self._active_pane = dst_cs.widget(new_current) if new_current >= 0 else self._active_pane

        if src_is_right and src_tw.count() == 0:
            self._teardown_split_group()

        try:
            self._apply_tab_grouping_for_pane(src_tw)
        except Exception:
            pass
        try:
            self._apply_tab_grouping_for_pane(dst_tw)
        except Exception:
            pass
        try:
            self.update_navigation_buttons()
        except Exception:
            pass
        self.save_pinned_tabs()
        self._schedule_session_snapshot()
        return True

    def move_tab_across_groups(self, source_tabwidget, content_widget, dest_tabwidget, dest_index):
        """把一个标签（连同其嵌入内容/历史/状态）从源标签组转移到目标标签组。

        content_widget 为被拖拽标签对应的 FileExplorerTab（以对象身份定位，避免索引漂移）。
        保持“固定标签在前”不变量；左侧主组不允许被拖空；右侧组拖空后自动收起分屏。
        返回 True 表示已成功转移。"""
        if content_widget is None:
            return False
        src_tw, src_cs, src_is_right = self._resolve_group(source_tabwidget)
        dst_tw, dst_cs, dst_is_right = self._resolve_group(dest_tabwidget)
        if src_tw is dst_tw or src_cs is None or dst_cs is None:
            return False
        src_index = src_cs.indexOf(content_widget)
        if src_index < 0:
            return False
        # 左侧主组必须至少保留一个标签页
        if not src_is_right and src_tw.count() <= 1:
            show_toast(self, tr("拖拽标签"), tr("左侧至少需要保留一个标签页。"), level="warning", duration=2000)
            return False
        # 跨组转移是一次明确的最终操作，清除拖拽中标志，确保两组标签切换处理完整执行
        self._tab_drag_in_progress = False
        title = src_tw.tabText(src_index)
        is_pinned = getattr(content_widget, 'is_pinned', False)
        was_separator = bool(getattr(content_widget, 'tab_group_separator_after', False))
        # 计算目标插入位置，并保持“固定标签在前”不变量
        dst_count = dst_tw.count()
        if dest_index is None or dest_index < 0 or dest_index > dst_count:
            dest_index = dst_count
        pinned_count = 0
        for i in range(dst_count):
            w = dst_cs.widget(i)
            if getattr(w, 'is_pinned', False):
                pinned_count += 1
        if is_pinned:
            dest_index = min(dest_index, pinned_count)
        else:
            dest_index = max(dest_index, pinned_count)
        if was_separator:
            # 单拖边界标签跨组时按普通成员处理，避免在目标位置重建旧分组边界。
            content_widget.tab_group_separator_after = False
            content_widget.tab_group_separator_color = ""
            content_widget.tab_group_separator_name = ""
        # 从源组移除（先内容栈后标签栏，保持索引同步）
        if hasattr(self, '_undock_single_pathbar'):
            self._undock_single_pathbar(content_widget)
        src_cs.removeWidget(content_widget)
        _remove_tab_and_page(src_tw, src_index)
        # 插入到目标组（占位标签 + 实际内容，索引保持同步）
        dst_cs.insertWidget(dest_index, content_widget)
        dst_tw.insertTab(dest_index, QWidget(), title)
        dst_tw.setCurrentIndex(dest_index)
        try:
            content_widget.update_tab_title()
        except Exception:
            pass
        self._apply_right_neighbor_grouping_for_moved_tabs(dst_tw, [content_widget])
        try:
            content_widget.set_refresh_active(True)
        except Exception:
            pass
        self._active_pane = content_widget
        # 源为右侧分屏组且已被拖空 → 收起分屏，回到单组
        if src_is_right and src_tw.count() == 0:
            self._teardown_split_group()
        try:
            self.update_navigation_buttons()
        except Exception:
            pass
        self.save_pinned_tabs()
        self._schedule_session_snapshot()
        return True

    def _on_group_tab_changed(self, target_tabwidget, index):
        """将标签切换分派到对应组的处理函数（左侧 on_tab_changed / 右侧 _on_split_tab_changed）。"""
        if target_tabwidget is not None and target_tabwidget is getattr(self, 'split_tab_widget', None):
            self._on_split_tab_changed(index)
        else:
            self.on_tab_changed(index)

    def _explorer_panes(self):
        """返回当前所有可交互的浏览面板：当前标签 + 分屏面板（若存在）。"""
        panes = []
        try:
            cur = self.get_current_tab_widget()
            if cur is not None and hasattr(cur, 'explorer'):
                panes.append(cur)
        except Exception:
            pass
        sp = self._get_split_pane()
        if sp is not None and hasattr(sp, 'explorer'):
            panes.append(sp)
        return panes

    def pane_at_global_pos(self, gx, gy):
        """返回屏幕坐标 (gx, gy) 命中的浏览面板（当前标签或分屏面板），未命中返回 None。"""
        from PyQt5.QtCore import QPoint
        pt = QPoint(int(gx), int(gy))
        for p in self._explorer_panes():
            try:
                ex = getattr(p, 'explorer', None)
                if ex is not None and ex.isVisible():
                    if ex.rect().contains(ex.mapFromGlobal(pt)):
                        return p
            except Exception:
                continue
        return None

    def set_active_pane_from_global_pos(self, gx, gy):
        """根据鼠标按下位置更新“活动面板”，供键盘快捷键/手势/双击定位目标面板。"""
        p = self.pane_at_global_pos(gx, gy)
        if p is not None and p is not getattr(self, '_active_pane', None):
            self._active_pane = p
            try:
                self.update_navigation_buttons()
            except Exception:
                pass

    def set_active_pane_to_group(self, target_tabwidget):
        """把“活动面板”显式设为指定标签组的当前面板。

        点击某一组的标签栏（即使未切换标签、不改变索引）也能可靠地把该组设为活动，
        使右上角按钮/终端/TortoiseGit 等作用于用户正在操作的一侧，而非总是左侧。"""
        try:
            if target_tabwidget is not None and target_tabwidget is getattr(self, 'split_tab_widget', None):
                p = self._get_split_pane()
            else:
                p = self.get_current_tab_widget()
            if p is not None and p is not getattr(self, '_active_pane', None):
                self._active_pane = p
                try:
                    self.update_navigation_buttons()
                except Exception:
                    pass
        except Exception:
            pass

    def get_active_pane(self):
        """返回当前操作应作用的浏览面板：最近交互的面板（含分屏），默认当前标签。

        分屏面板被关闭或引用失效后回退到当前标签，避免引用已销毁对象。
        以 `is` 身份比较，不解引用底层 C++ 对象，对已销毁 QWidget 安全。"""
        pane = getattr(self, '_active_pane', None)
        if pane is not None:
            if pane is self._get_split_pane():
                return pane
            try:
                if pane is self.get_current_tab_widget():
                    return pane
            except Exception:
                pass
            self._active_pane = None
        return self.get_current_tab_widget()

    def get_active_group_tabwidget(self):
        """返回当前活动面板所属的标签组 QTabWidget（右侧分屏当前面板 → split_tab_widget，否则左侧）。

        供手势/快捷键的“关闭当前标签、新建标签、恢复关闭标签”等操作定位到用户正在操作的一侧，
        避免在右侧分屏画手势时这些动作错误地作用于左侧组。"""
        try:
            pane = getattr(self, '_active_pane', None)
            if pane is not None and pane is self._get_split_pane():
                return self.split_tab_widget
        except Exception:
            pass
        return self.tab_widget

    def _set_restore_nav_guard(self):
        """窗口从最小化恢复时，设置 guard 抑制 IEB 树面板自动展开的虚假导航"""
        tab = self.get_current_tab_widget()
        if tab:
            tab._restore_guard_until = time.monotonic() + 2.0

    def _hibernate_idle_tabs(self):
        """后台标签超过设定时间未访问时释放其 Shell 视图。"""
        try:
            minutes = int(self.config.get("tab_hibernate_minutes", 30) or 0)
        except (TypeError, ValueError):
            minutes = 30
        if minutes <= 0:
            return 0
        cutoff = time.monotonic() - minutes * 60
        memory = get_system_memory_status()
        if memory is not None and memory[2] >= MEMORY_PRESSURE_PERCENT:
            # 系统内存紧张：提前释放闲置超过数分钟的后台标签，而不必等到设定时长。
            cutoff = max(cutoff, time.monotonic() - MEMORY_PRESSURE_IDLE_MINUTES * 60)
        released = 0
        for _tabs, stack in self._all_groups():
            current = stack.currentWidget()
            for index in range(stack.count()):
                tab = stack.widget(index)
                if tab is None or tab is current or not hasattr(tab, 'hibernate_shell_view'):
                    continue
                last_active = getattr(tab, '_last_active_at', None)
                if last_active is not None and last_active <= cutoff and tab.hibernate_shell_view():
                    released += 1
        if released:
            debug_print(f"[Hibernate] Released {released} idle tab(s) after {minutes} min")
            self._schedule_tab_labels()
        return released

    def _schedule_tab_labels(self):
        if getattr(self, '_restoring_tab_batch', False):
            return
        if not hasattr(self, '_tab_labels_timer'):
            self._tab_labels_timer = QTimer(self)
            self._tab_labels_timer.setSingleShot(True)
            self._tab_labels_timer.timeout.connect(self._refresh_tab_labels)
        self._tab_labels_timer.start(0)

    def _refresh_tab_labels(self):
        if not hasattr(self, 'content_stack'):
            return
        entries = [(tabs, index, stack.widget(index)) for tabs, stack in self._all_groups()
                   for index in range(min(tabs.count(), stack.count()))]
        state = [(_i18n._app_language, id(tabs), id(pane), getattr(pane, 'current_path', ''),
                  bool(getattr(pane, 'is_pinned', False)), _tab_git_branch(pane),
                  bool(getattr(pane, '_hibernated', False))) for tabs, _index, pane in entries]
        if state == getattr(self, '_tab_label_state', None):
            return
        self._tab_label_state = state
        from PyQt5.QtGui import QIcon
        labels = _tab_display_labels([str(getattr(pane, 'current_path', '') or '') for _tabs, _index, pane in entries])
        for (tabs, index, pane), label in zip(entries, labels):
            pane._display_tab_label = label
            pinned = bool(getattr(pane, 'is_pinned', False))
            tabs.setTabText(index, label)
            tabs.setTabIcon(index, _pinned_tab_icon() if pinned else QIcon())
            path = str(getattr(pane, 'current_path', '') or '')
            tip = [tr('已固定')] if pinned else []
            tip.append(path)
            branch = _tab_git_branch(pane)
            if branch:
                tip.append(tr('Git 分支: {}').format(branch))
            if getattr(pane, '_hibernated', False):
                tip.append(tr('已休眠，切换到该标签时重新加载'))
            tabs.setTabToolTip(index, '\n'.join(tip))
        for tabs, _stack in self._all_groups():
            bar = tabs.tabBar()
            if getattr(bar, '_multi_row', False):
                bar._schedule_row_layout()

    def _normalize_path_for_compare(self, path):
        """将路径标准化用于比较（Windows 不区分大小写）。"""
        if not path:
            return ""
        try:
            if path.startswith('shell:'):
                return path.lower()
            return os.path.normcase(os.path.normpath(path))
        except Exception:
            return str(path).lower()

    def find_tab_index_by_path(self, path):
        """查找已打开路径对应的标签索引，不存在返回 -1。"""
        target = self._normalize_path_for_compare(path)
        if not target:
            return -1
        for i in range(self.tab_widget.count()):
            tab = self.get_tab_widget(i)
            current_path = getattr(tab, 'current_path', '') if tab else ''
            if self._normalize_path_for_compare(current_path) == target:
                return i
        return -1

    def is_path_open(self, path):
        """路径是否已在任一标签中打开。"""
        return self.find_tab_index_by_path(path) >= 0
    

    def go_up_current_tab(self):
        current_tab = self.get_active_pane()
        if hasattr(current_tab, 'go_up'):
            current_tab.go_up(force=True)
    
    def go_back_current_tab(self):
        """后退当前标签页"""
        current_tab = self.get_active_pane()
        if current_tab and hasattr(current_tab, 'go_back'):
            current_tab.go_back()
    
    def go_forward_current_tab(self):
        """前进当前标签页"""
        current_tab = self.get_active_pane()
        if current_tab and hasattr(current_tab, 'go_forward'):
            current_tab.go_forward()
    
    def update_navigation_buttons(self):
        """更新前进后退按钮状态"""
        current_tab = self.get_active_pane()
        if current_tab and hasattr(current_tab, 'can_go_back'):
            self.back_button.setEnabled(current_tab.can_go_back())
        else:
            self.back_button.setEnabled(False)
        
        if current_tab and hasattr(current_tab, 'can_go_forward'):
            self.forward_button.setEnabled(current_tab.can_go_forward())
        else:
            self.forward_button.setEnabled(False)
        self._update_active_pane_indicator()

    def _update_active_pane_indicator(self):
        if not hasattr(self, 'content_stack'):
            return
        split = bool(getattr(self, '_split_active', False))
        current = self.get_active_pane()
        for tab_widget, stack in self._all_groups():
            if stack is None or tab_widget is None:
                continue
            pane = stack.widget(tab_widget.currentIndex())
            active = not split or pane is current
            tabbar = tab_widget.tabBar()
            if tabbar.property('activePane') != active:
                tabbar.setProperty('activePane', active)
                tabbar.style().unpolish(tabbar)
                tabbar.style().polish(tabbar)
                tabbar.update()
            path_bar = getattr(pane, 'path_bar', None)
            if path_bar is not None:
                path_bar.set_pane_active(active, split)
        self._refresh_context_actions()

    def _refresh_context_actions(self):
        split = bool(getattr(self, '_split_active', False))
        pane = self.get_active_pane() if hasattr(self, 'content_stack') else None
        if hasattr(self, '_update_git_status_display'):
            self._update_git_status_display()
        path = str(getattr(pane, 'current_path', '') or '')
        local = bool(path) and not path.startswith(('shell:', '::'))
        side = tr('右侧') if split and pane is self._get_split_pane() else tr('左侧')
        scope = tr('作用于{}').format(side) if split else tr('作用于当前目录')
        for name in ('search_button', 'back_button', 'forward_button', 'cmd_button',
                     'powershell_button', 'git_bash_button', 'git_log_button', 'git_commit_button'):
            button = getattr(self, name, None)
            if button is None:
                continue
            base = (_toolbar_hotkey_tooltip(self, name) if name in _TOOLBAR_HOTKEY_TOOLTIPS
                    else str(button.property('pane_hint') or button.toolTip()))
            reason = tr('请先打开一个文件夹') if name == 'search_button' and not local else ''
            if name == 'search_button':
                button.setEnabled(local)
                button.setProperty('unavailable_reason', reason)
            button.setToolTip('\n'.join(part for part in (base, scope, path, reason) if part))
            button.setAccessibleName(base + ' · ' + scope)
        action = getattr(self, 'sync_browse_action', None)
        if action is not None:
            reason = '' if split else tr('请先开启左右分屏')
            action.setEnabled(split)
            action.setProperty('unavailable_reason', reason)
            action.setToolTip(reason or tr('同步进入子目录和返回上级；不联动滚动条、选中项或文件内容'))
        controls = getattr(self, 'split_controls', None)
        if controls is not None:
            controls.setVisible(split)
            self.directory_compare_action.setText(tr('目录差异比较...'))
            self.sync_browse_button.setText(tr('同步导航：开') if getattr(self, '_sync_browse', False)
                                            else tr('同步导航：关'))
            self.split_scope_label.setText(tr('当前操作：{}').format(side))
            self.split_scope_label.setToolTip(path)
            if split and hasattr(self, 'split_copy_button'):
                right = pane is self._get_split_pane()
                target = self.get_current_tab_widget() if right else self._get_split_pane()
                destination = str(getattr(target, 'current_path', '') or '')
                self.split_scope_label.setToolTip(f'{path} → {destination}')
                for button, text in ((self.split_copy_button, tr('复制到左侧') if right else tr('复制到右侧')),
                                     (self.split_move_button, tr('移动到左侧') if right else tr('移动到右侧'))):
                    button.setText(text)
                    button.setToolTip(f'{text}\n{destination}')
                    button.setAccessibleName(text)
                    button.setEnabled(local and bool(destination) and not destination.startswith(('shell:', '::')))
        for attr, label, command in (
                ('create_new_file_action', '在当前目录新建文件...', 'create_new_file'),
                ('create_new_folder_action', '在当前目录新建文件夹...', 'create_new_folder')):
            action = getattr(self, attr, None)
            if action is not None:
                action.setEnabled(local)
                action.setProperty('unavailable_reason', '' if local else tr('请先打开一个文件夹'))
                action.setText(_hotkey_hint(self.config, tr(label), command))
        swap_action = getattr(self, 'swap_split_panes_action', None)
        if swap_action is not None:
            swap_action.setEnabled(split)
            swap_action.setProperty('unavailable_reason', '' if split else tr('请先开启分屏'))
            swap_action.setText(_hotkey_hint(self.config, tr('交换左右分屏'), 'swap_split_panes'))
        for attr, label, command in (('command_palette_action', '查找功能', 'command_palette'),
                                     ('quick_open_action', '快速打开...', 'quick_open'),
                                     ('color_theme_action', '颜色主题...', 'color_theme'),
                                     ('frequent_dirs_action', '常用目录...', 'frequent_dirs')):
            action = getattr(self, attr, None)
            if action is not None:
                action.setText(_hotkey_hint(self.config, tr(label), command))
    def _resize_tools_button(self):
        button = getattr(self, 'workspace_tools_button', None)
        if button is None:
            return
        button.setText(tr('工具'))
        expanded = self.width() >= int(900 * self.dpi_scale)
        button.setToolButtonStyle(Qt.ToolButtonTextBesideIcon if expanded else Qt.ToolButtonIconOnly)
        width = max(int(32 * self.dpi_scale), button.sizeHint().width()) if expanded else int(32 * self.dpi_scale)
        button.setFixedWidth(width)

    def _palette_commands(self, owner):
        """命令面板中的功能：工具菜单的所有动作，加上工具栏按钮（以临时动作代为点击）。"""
        from .commands import menu_commands
        commands = [(label, action) for label, action in menu_commands(self.workspace_tools_menu)
                    if action is not self.command_palette_action]
        for name, label in (
                ('add_tab_button', '新建标签页'), ('reopen_tab_button', '恢复关闭的标签页'),
                ('search_button', '搜索当前文件夹'),
                ('back_button', '后退'), ('forward_button', '前进'), ('split_view_btn', '分屏对比'),
                ('insert_group_btn', '插入分组'), ('bookmark_button', '书签管理'),
                ('cmd_button', '打开命令提示符'), ('powershell_button', '打开 PowerShell'),
                ('git_bash_button', '打开 Git Bash'), ('git_log_button', '打开 TortoiseGit 日志'),
                ('git_commit_button', '打开 TortoiseGit 提交'), ('calculator_button', '计算器'),
                ('settings_button', '设置'), ('ai_chat_btn', 'AI 助手面板')):
            if name == 'ai_chat_btn' and not ENABLE_AI_MCP:
                continue
            button = getattr(self, name)
            text = _toolbar_hotkey_tooltip(self, name) if name in _TOOLBAR_HOTKEY_TOOLTIPS else tr(label)
            action = QAction(button.icon(), text, owner)
            action.setToolTip(button.toolTip())
            available = button.isEnabled() and (name in self._TITLE_TOOL_BUTTONS or not button.isHidden())
            action.setEnabled(available)
            action.setProperty('unavailable_reason', '' if available else (
                button.property('unavailable_reason') or tr('当前不可用，请检查设置或当前标签状态')))
            action.triggered.connect(button.click)
            commands.append((text, action))
        return commands

    def _palette_anchor(self):
        """快速输入浮层的定位区域：工具栏下方的整个窗口宽度（全局坐标）。"""
        from PyQt5.QtCore import QPoint, QRect
        origin = self.mapToGlobal(QPoint(0, 0))
        bar = getattr(self, 'titlebar_widget', None)
        top = bar.mapToGlobal(QPoint(0, bar.height())).y() if bar is not None and bar.isVisible() else origin.y()
        return QRect(origin.x(), top, self.width(), max(0, origin.y() + self.height() - top))

    def show_command_palette(self):
        """VS Code Ctrl+Shift+P：以 > 前缀打开快速输入，删去 > 即可搜索标签、书签和常用目录。"""
        self._show_quick_input('>')

    def show_quick_open(self):
        """VS Code Ctrl+P：在已开标签、书签、常用目录和最近关闭的标签之间跳转。"""
        self._show_quick_input('')

    def _show_quick_input(self, prefix):
        from .commands import CommandPalette
        if getattr(self, '_quick_input_open', False):
            return
        self._refresh_context_actions()
        self._rebuild_external_tools_menu()
        palette = CommandPalette(self, quick_open=self._quick_open_entries, open_path=self._open_typed_path)
        palette.set_commands(self._palette_commands(palette), self.config.get('recent_commands', []))
        palette.query.setText(prefix)
        self._quick_input_open = True
        try:
            accepted = palette.run(self._palette_anchor())
        finally:
            self._quick_input_open = False
            self._guard_shortcuts_after_modal()
        if accepted and palette.selected_action is not None:
            self._remember_command(palette.selected_label)
            palette.selected_action.trigger()
        elif accepted and palette.selected_entry is not None:
            palette.selected_entry['run']()
        palette.deleteLater()

    def _remember_command(self, label):
        from .commands import command_key, MAX_RECENT_COMMANDS
        key = command_key(label)
        if not key:
            return
        recent = [item for item in self.config.get('recent_commands', []) if isinstance(item, str) and item != key]
        self.config['recent_commands'] = ([key] + recent)[:MAX_RECENT_COMMANDS]
        self.save_config()

    def show_color_theme_picker(self):
        """VS Code 式颜色主题选择：上下键实时预览，Enter 保存，Esc 或点到别处还原。"""
        from .commands import CommandPalette
        if getattr(self, '_quick_input_open', False):
            return
        saved = _theme.normalize_mode(self.config.get('theme', 'system'))
        system_hint = f"{_theme.theme_label('light')} / {_theme.theme_label('dark')}"
        entries = [{'id': theme_id, 'label': label, 'group': _theme.theme_group_label(group),
                    'description': system_hint if theme_id == 'system' else ''}
                   for theme_id, label, group in _theme.theme_choices()]
        palette = CommandPalette(self)
        palette.set_theme_choices(entries, saved, self._preview_theme)
        self._quick_input_open = True
        self._theme_preview_active = True
        try:
            accepted = palette.run(self._palette_anchor())
        finally:
            self._quick_input_open = False
            self._theme_preview_active = False
            self._guard_shortcuts_after_modal()
        chosen = palette.selected_entry['id'] if accepted and palette.selected_entry else None
        palette.deleteLater()
        if chosen is not None and chosen != saved:
            self.config['theme'] = chosen
            self.save_config()
        self.apply_theme_config(force_refresh=chosen is not None)

    def _preview_theme(self, theme_id):
        """预览只换界面配色；Shell 视图等确定后再按需重建。"""
        if _theme.set_theme(theme_id):
            self._apply_window_palettes()
            chat_panel = getattr(self, 'chat_panel', None)
            if chat_panel is not None:
                chat_panel.apply_theme()

    def _quick_open_entries(self):
        """快速打开的条目：已开标签、书签、常用目录、最近关闭，同一路径只保留最先出现的一项。"""
        from PyQt5.QtCore import QUrl
        from PyQt5.QtWidgets import QStyle
        folder_icon = self.style().standardIcon(QStyle.SP_DirIcon)
        entries, by_path = [], {}

        def add(group, label, path, run, icon=None, aliases=''):
            key = self._normalize_path_for_compare(path) if path else ''
            if key and key in by_path:
                by_path[key]['aliases'] += ' ' + ' '.join(filter(None, (label, aliases)))  # 书签名等别名仍可搜到已打开的标签
                return
            entry = {'group': group, 'label': label or path, 'description': path, 'run': run,
                     'icon': icon if icon is not None and not icon.isNull() else folder_icon, 'aliases': aliases}
            entries.append(entry)
            if key:
                by_path[key] = entry

        self._refresh_tab_labels()
        for side, (tabs, stack) in enumerate(self._all_groups()):
            if tabs is None or stack is None:
                continue
            for index in range(min(tabs.count(), stack.count())):
                pane = stack.widget(index)
                add(tr('打开的标签'), tabs.tabText(index), str(getattr(pane, 'current_path', '') or ''),
                    lambda pane=pane: self._activate_pane(pane), tabs.tabIcon(index), tr('右侧') if side else '')
        for node, folders in self._iter_bookmark_nodes():
            url = str(node.get('url', ''))
            if url.lower().startswith('file:'):
                path = os.path.normpath(QUrl(url).toLocalFile())
            else:
                path = url if url.lower().startswith('shell:') else os.path.normpath(url)
            add(tr('书签'), str(node.get('name', '')), path, lambda node=node: self.open_bookmark_node(node),
                aliases=folders)
        for item in self._get_frequent_dirs().ranked(limit=200):
            path = item['path']
            add(tr('常用目录'), os.path.basename(path.rstrip('\\/')) or path, path,
                lambda path=path: self._open_quick_path(path))
        for info in list(self.closed_tabs_history):
            path = str(info.get('path', ''))
            add(tr('最近关闭'), str(info.get('title', '') or path), path,
                lambda info=info: self._reopen_closed_entry(info))
        return entries

    def _iter_bookmark_nodes(self):
        """按书签栏顺序列出可打开的书签节点及其所在文件夹名。"""
        def walk(node, trail):
            for child in node.get('children', []) or []:
                if not isinstance(child, dict):
                    continue
                if child.get('type') == 'folder':
                    yield from walk(child, f"{trail} {child.get('name', '')}".strip())
                elif child.get('type') == 'url' and child.get('url') and not self._is_group_separator_node(child):
                    yield child, trail

        tree = self.bookmark_manager.get_tree()
        for root in (tree.values() if isinstance(tree, dict) else ()):
            if isinstance(root, dict):
                yield from walk(root, '')

    def _activate_pane(self, pane):
        for tabs, stack in self._all_groups():
            index = stack.indexOf(pane) if stack is not None else -1
            if index >= 0:
                tabs.setCurrentIndex(index)
                self.set_active_pane_to_group(tabs)
                return True
        return False

    def _open_quick_path(self, path):
        """已在某个标签打开时切过去，否则在活动标签组新建标签。"""
        key = self._normalize_path_for_compare(path)
        for _tabs, stack in self._all_groups():
            for index in range(stack.count() if stack is not None else 0):
                pane = stack.widget(index)
                if self._normalize_path_for_compare(getattr(pane, 'current_path', '') or '') == key:
                    return self._activate_pane(pane)
        if not _tab_target_available(path):
            show_toast(self, tr("路径错误"), tr("路径不存在: {}").format(path), level="warning")
            return False
        self.add_new_tab(path, is_shell=path.startswith('shell:'), target_tabwidget=self.get_active_group_tabwidget())
        return True

    def _open_typed_path(self, text):
        """快速打开中直接输入的路径：文件夹在标签中打开，文件则打开所在文件夹并选中它。"""
        path = os.path.expandvars(text.strip().strip('"'))
        if path.lower().startswith('shell:'):
            return self._open_quick_path(path)
        path = os.path.normpath(path)
        if not is_network_path(path) and os.path.isfile(path):
            return self.add_new_tab(os.path.dirname(path), select_file=path,
                                    target_tabwidget=self.get_active_group_tabwidget()) >= 0
        return self._open_quick_path(path)

    def _reopen_closed_entry(self, info):
        if info in self.closed_tabs_history:
            self.closed_tabs_history.remove(info)
        self.add_new_tab(info.get('path', ''), is_shell=info.get('is_shell', False),
                         target_tabwidget=self.get_active_group_tabwidget())
        if hasattr(self, 'reopen_tab_button'):
            self.reopen_tab_button.setEnabled(bool(self.closed_tabs_history))
    
    def open_tortoisegit_log_current_tab(self):
        """打开当前标签页的 TortoiseGit 日志（作用于活动面板，分屏时跟随最近交互的一侧）"""
        current_tab = self.get_active_pane()
        if current_tab and hasattr(current_tab, 'open_tortoisegit_log'):
            current_tab.open_tortoisegit_log()
    
    def open_tortoisegit_commit_current_tab(self):
        """打开当前标签页的 TortoiseGit 提交窗口（作用于活动面板，分屏时跟随最近交互的一侧）"""
        current_tab = self.get_active_pane()
        if current_tab and hasattr(current_tab, 'open_tortoisegit_commit'):
            current_tab.open_tortoisegit_commit()

    def _get_current_tab_launch_dir(self):
        """获取适合外部终端启动的当前标签页目录（作用于活动面板，分屏时跟随最近交互的一侧）。"""
        current_tab = self.get_active_pane()
        current_path = getattr(current_tab, 'current_path', '') if current_tab else ''

        if not current_path:
            show_toast(self, tr("提示"), tr("当前没有可用的标签页路径"), level="warning")
            return None
        if isinstance(current_path, str) and current_path.startswith('shell:'):
            show_toast(self, tr("提示"), tr("当前为特殊路径，无法定位到 cmd 或 PowerShell"), level="warning")
            return None
        if os.path.isdir(current_path):
            return normalize_external_launch_dir(current_path)
        if os.path.exists(current_path):
            return normalize_external_launch_dir(os.path.dirname(current_path))
        show_toast(self, tr("提示"), tr("当前标签页路径无效"), level="warning")
        return None

    def get_preferred_terminal_tool(self):
        return normalize_terminal_tool_name(self.config.get('preferred_terminal_tool', 'cmd'))

    def open_preferred_terminal_current_tab(self):
        current_dir = self._get_current_tab_launch_dir()
        if not current_dir:
            return
        try:
            launch_shell_tool(self.get_preferred_terminal_tool(), current_dir)
        except FileNotFoundError as e:
            show_toast(self, tr("提示"), str(e), level="warning")
        except Exception as e:
            show_toast(self, tr("错误"), tr("无法打开默认终端: {}").format(e), level="error")

    def open_cmd_current_tab(self):
        """在当前标签页目录打开 cmd。"""
        current_dir = self._get_current_tab_launch_dir()
        if not current_dir:
            return
        try:
            launch_shell_tool('cmd', current_dir)
        except Exception as e:
            show_toast(self, tr("错误"), tr("无法打开 cmd: {}").format(e), level="error")

    def open_powershell_current_tab(self):
        """在当前标签页目录打开 PowerShell。"""
        current_dir = self._get_current_tab_launch_dir()
        if not current_dir:
            return
        try:
            launch_shell_tool('powershell', current_dir)
        except Exception as e:
            show_toast(self, tr("错误"), tr("无法打开 PowerShell: {}").format(e), level="error")

    def open_git_bash_current_tab(self):
        """在当前标签页目录打开 Git Bash。"""
        current_dir = self._get_current_tab_launch_dir()
        if not current_dir:
            return
        try:
            launch_shell_tool('git-bash', current_dir)
        except FileNotFoundError as e:
            show_toast(self, tr("提示"), str(e), level="warning")
        except Exception as e:
            show_toast(self, tr("错误"), tr("无法打开 Git Bash: {}").format(e), level="error")

    def open_calculator(self):
        """打开系统计算器。"""
        try:
            launch_shell_tool('calculator')
        except OSError as e:
            show_toast(self, tr("提示"), str(e), level="warning")
        except Exception as e:
            show_toast(self, tr("错误"), tr("无法打开计算器: {}").format(e), level="error")

    def _open_windows_tool(self, target, name):
        try:
            os.startfile(target)
        except OSError as error:
            show_toast(self, tr("错误"), tr("无法打开 {}: {}").format(name, error), level="error")
    
    def apply_tortoisegit_buttons_config(self):
        """根据配置显示/隐藏 TortoiseGit 按钮"""
        enable = self.config.get("enable_tortoisegit_buttons", False)
        if hasattr(self, 'git_log_button'):
            self.git_log_button.setVisible(enable)
        if hasattr(self, 'git_commit_button'):
            self.git_commit_button.setVisible(enable)
        if hasattr(self, 'git_tools_separator'):
            self.git_tools_separator.setVisible(enable)
        # 快捷方式区与右侧工具组之间始终保留视觉间隔（与 Git 显示状态解耦）。
        if hasattr(self, 'shortcut_git_separator'):
            self.shortcut_git_separator.setVisible(self.config.get("enable_title_shortcuts", True))
        self._refresh_titlebar_layout_now()

    _TITLE_TOOL_BUTTONS = {'cmd_button': 'cmd', 'powershell_button': 'powershell',
                           'git_bash_button': 'git-bash', 'calculator_button': 'calculator'}

    def apply_title_tool_visibility(self):
        shown = set(self.config.get('pinned_title_tools', [])) | {self.get_preferred_terminal_tool()}
        for name, tool in self._TITLE_TOOL_BUTTONS.items():
            getattr(self, name).setVisible(tool in shown)

    def _sync_title_tool_pin(self, action, tool):
        preferred = tool == self.get_preferred_terminal_tool()
        action.blockSignals(True)
        action.setChecked(preferred or tool in self.config.get('pinned_title_tools', []))
        action.setEnabled(not preferred)
        action.blockSignals(False)

    def toggle_title_tool(self, tool, checked):
        pins = set(self.config.get('pinned_title_tools', []))
        (pins.add if checked else pins.discard)(tool)
        self.config['pinned_title_tools'] = sorted(pins)
        self.apply_title_tool_visibility()
        self.save_config()

    def apply_title_shortcuts_config(self):
        """根据配置显示/隐藏标题栏快捷方式区域。"""
        enable = self.config.get("enable_title_shortcuts", False)
        self.apply_title_tool_visibility()
        if hasattr(self, 'title_shortcut_bar'):
            self.title_shortcut_bar.setVisible(enable)
            # 从关闭切回开启时，立即按配置重建按钮，确保已保存快捷方式可见。
            if enable:
                self.refresh_title_shortcuts_ui()
        if hasattr(self, 'shortcut_git_separator'):
            self.shortcut_git_separator.setVisible(enable)
        self._refresh_titlebar_layout_now()

    def _refresh_titlebar_layout_now(self):
        """显隐标题栏控件后立即刷新布局，避免按钮左移延迟到下一次重绘。"""
        titlebar = getattr(self, 'titlebar_widget', None)
        if not titlebar:
            return
        layout = titlebar.layout()
        if layout is not None:
            layout.invalidate()
            layout.activate()
        titlebar.updateGeometry()
        titlebar.update()
        QApplication.sendPostedEvents(None, QEvent.LayoutRequest)

    def refresh_title_shortcuts_ui(self):
        """刷新标题栏快捷方式按钮。"""
        if not hasattr(self, 'title_shortcut_bar'):
            return
        shortcuts = self.config.get("title_shortcuts", [])
        if not isinstance(shortcuts, list):
            shortcuts = []
        cleaned = []
        for path in shortcuts:
            if isinstance(path, str) and path and os.path.exists(path) and path not in cleaned:
                cleaned.append(path)
        if cleaned != shortcuts:
            self.config["title_shortcuts"] = cleaned
            self.save_config()
        self.title_shortcut_bar.set_shortcuts(cleaned)

    def on_title_shortcut_dropped(self, path):
        """处理拖入标题栏快捷方式区域的启动文件。"""
        if not is_supported_title_shortcut_path(path):
            return
        shortcuts = self.config.get("title_shortcuts", [])
        if not isinstance(shortcuts, list):
            shortcuts = []
        if path in shortcuts:
            return
        # 新拖入的快捷方式优先放在左侧
        shortcuts.insert(0, path)
        self.config["title_shortcuts"] = shortcuts[:20]
        self.refresh_title_shortcuts_ui()
        self.save_config()

    def on_title_shortcuts_changed(self, paths):
        """处理标题栏快捷方式顺序/删除变更。"""
        self.config["title_shortcuts"] = list(paths or [])[:20]
        self.save_config()

    def open_title_shortcut(self, path):
        """点击标题栏快捷方式后启动对应程序。"""
        if not path or not os.path.exists(path):
            show_toast(self, tr("提示"), tr("快捷方式不存在，已从列表移除"), level="warning")
            shortcuts = self.config.get("title_shortcuts", [])
            if path in shortcuts:
                shortcuts = [p for p in shortcuts if p != path]
                self.config["title_shortcuts"] = shortcuts
                self.refresh_title_shortcuts_ui()
                self.save_config()
            return
        try:
            display_name = os.path.splitext(os.path.basename(path))[0] or os.path.basename(path)
            lower_path = path.lower()
            if os.name == 'nt' and lower_path.endswith('.ps1'):
                launch_detached([
                    'powershell.exe',
                    '-ExecutionPolicy',
                    'Bypass',
                    '-File',
                    path,
                ], cwd=os.path.dirname(path) or None)
            elif os.name == 'nt' and lower_path.endswith(('.bat', '.cmd')):
                launch_detached(['cmd.exe', '/c', 'start', '', path], cwd=os.path.dirname(path) or None)
            elif os.name == 'nt':
                os.startfile(path)
            else:
                launch_detached([path])
            show_toast(self, tr("已启动"), tr("运行: {}").format(display_name), level="info")
        except Exception as e:
            show_toast(self, tr("错误"), tr("无法启动快捷方式: {}").format(e), level="error")

    def toggle_split_view(self):
        """切换左右分屏：把当前标签移动到右侧标签组；再次触发则把右侧标签移回左侧并关闭分屏。

        与“复制视图”不同，这里移动的是真实标签内容（含其嵌入的资源管理器、历史与状态），
        右侧拥有自己的标签栏（位于书签栏上方，与左侧并排），并支持双击空白处新建标签、
        关闭、拖拽等原生功能。左右两侧均为完整可交互标签组，快捷键/手势作用于最近点击的面板。"""
        if getattr(self, '_split_active', False):
            self._merge_split_back()
            show_toast(self, tr("分屏对比"), tr("已将右侧标签合并回左侧。"), level="info", duration=1500)
        else:
            self._enter_split_view()

    def _on_split_tab_changed(self, index):
        """右侧标签组当前项变化：同步右侧内容栈，仅当前标签保持刷新，其余暂停以避免卡顿。"""
        scs = getattr(self, 'split_content_stack', None)
        if scs is None:
            return
        if 0 <= index < scs.count():
            scs.setCurrentIndex(index)
        # 拖拽重排期间仅同步显示，跳过重型刷新切换（与左侧 on_tab_changed 一致）
        if getattr(self, '_tab_drag_in_progress', False):
            return
        self._reveal_hidden_current_tab(getattr(self, 'split_tab_widget', None), index)
        # 仅右侧当前可见标签保持高频刷新；其余右侧后台标签暂停轮询，
        # 避免多次切换后累积多个活跃面板导致 COM/scandir 高频轮询卡顿
        for i in range(scs.count()):
            tab_item = scs.widget(i)
            if tab_item and hasattr(tab_item, 'set_refresh_active'):
                try:
                    tab_item.set_refresh_active(i == index)
                except Exception:
                    pass
        content = scs.widget(index) if 0 <= index < scs.count() else None
        if content is not None:
            self._active_pane = content
        try:
            self.update_navigation_buttons()
        except Exception:
            pass

    def _get_split_pane(self):
        """返回右侧分屏标签组当前显示的面板（FileExplorerTab），未分屏返回 None。"""
        if not getattr(self, '_split_active', False):
            return None
        stw = getattr(self, 'split_tab_widget', None)
        scs = getattr(self, 'split_content_stack', None)
        if stw is None or scs is None or stw.count() == 0:
            return None
        idx = stw.currentIndex()
        if 0 <= idx < scs.count():
            return scs.widget(idx)
        return None

    def _sync_split_tabbar_width(self):
        """分屏模式下左右标签栏已分别内嵌于各自面板顶部，随分割器自动对齐。"""
        return

    def _undock_single_pathbar(self, only_tab=None):
        """将当前停靠在单屏顶部地址槽中的 path_bar 归还其所属标签页。"""
        from PyQt5 import sip
        docked_tab = getattr(self, '_docked_pathbar_tab', None)
        docked_bar = getattr(self, '_docked_pathbar_widget', None)
        if docked_tab is None and docked_bar is None:
            return
        if only_tab is not None and docked_tab is not only_tab:
            return
        self._docked_pathbar_tab = None
        self._docked_pathbar_widget = None
        slot_layout = getattr(self, '_single_pathbar_layout', None)
        if docked_bar is not None and not sip.isdeleted(docked_bar):
            if slot_layout is not None:
                try:
                    slot_layout.removeWidget(docked_bar)
                except RuntimeError:
                    pass
            if docked_tab is not None and not sip.isdeleted(docked_tab):
                tab_layout = docked_tab.layout()
                if tab_layout is not None:
                    tab_layout.insertWidget(0, docked_bar)
                else:
                    docked_bar.setParent(docked_tab)
                docked_bar.show()

    def _sync_single_pane_pathbar(self, *_args):
        """单屏 Chrome 模式下把当前活动标签的 path_bar 无缝停靠在标签栏正下方、书签栏正上方；分屏时归还各自面板。"""
        from PyQt5 import sip
        slot = getattr(self, '_single_pathbar_slot', None)
        slot_layout = getattr(self, '_single_pathbar_layout', None)
        if slot is None or slot_layout is None:
            return
        if getattr(self, '_split_active', False):
            self._undock_single_pathbar()
            slot.setVisible(False)
            return
        cs = getattr(self, 'content_stack', None)
        tab = cs.currentWidget() if cs is not None else None
        bar = getattr(tab, 'path_bar', None)
        if (tab is getattr(self, '_docked_pathbar_tab', None)
                and bar is getattr(self, '_docked_pathbar_widget', None)
                and isinstance(bar, QWidget) and not sip.isdeleted(bar)):
            slot.setVisible(True)
            return
        self._undock_single_pathbar()
        if isinstance(bar, QWidget) and not sip.isdeleted(bar):
            tab_layout = tab.layout() if tab is not None else None
            if tab_layout is not None:
                tab_layout.removeWidget(bar)
            slot_layout.addWidget(bar)
            bar.show()
            h = bar.height() or bar.sizeHint().height()
            if h > 0:
                slot.setFixedHeight(h)
            slot.setVisible(True)
            self._docked_pathbar_tab = tab
            self._docked_pathbar_widget = bar
        else:
            slot.setVisible(False)

    def toggle_bookmark_bar(self, visible):
        self.config['show_bookmark_bar'] = bool(visible)
        self._sync_bookmark_bar_placement()
        self.save_config()

    def _sync_bookmark_bar_placement(self):
        """单屏时书签栏位于地址栏下方（Chrome 秩序）；分屏时移至全局顶部，让左右面板各自保持「标签↔地址→文件」纯净工作台。"""
        menu_bar = getattr(self, 'menu_bar', None)
        single_slot = getattr(self, '_single_bookmark_slot', None)
        single_layout = getattr(self, '_single_bookmark_layout', None)
        global_slot = getattr(self, '_global_bookmark_slot', None)
        global_layout = getattr(self, '_global_bookmark_layout', None)
        if menu_bar is None or single_slot is None or global_slot is None:
            return
        visible = self.config.get('show_bookmark_bar', True)
        if getattr(self, '_split_active', False):
            single_layout.removeWidget(menu_bar)
            global_layout.addWidget(menu_bar)
            menu_bar.setVisible(visible)
            single_slot.setVisible(False)
            global_slot.setVisible(visible)
        else:
            global_layout.removeWidget(menu_bar)
            single_layout.addWidget(menu_bar)
            menu_bar.setVisible(visible)
            global_slot.setVisible(False)
            single_slot.setVisible(visible)

    def _activate_split_layout(self):
        """显示右侧分屏组的 UI 布局（加入分割器、切换全局书签栏、设置尺寸与折叠属性）。

        供“进入分屏”与“启动/崩溃恢复”共用，只负责布局，不涉及具体标签内容。"""
        self._split_active = True
        self._sync_single_pane_pathbar()
        self._sync_bookmark_bar_placement()
        right_pane = getattr(self, '_right_pane_widget', self.split_content_stack)
        if self.splitter.indexOf(right_pane) < 0:
            self.splitter.insertWidget(1, right_pane)
        right_pane.setVisible(True)
        self.split_content_stack.setVisible(True)
        self.split_tab_widget.setVisible(True)
        self._update_tab_bar_height()
        # 分屏后：左侧面板(0)、右侧面板(1) 不可折叠，AI 面板(2) 可折叠（如果存在）
        try:
            self.splitter.setCollapsible(0, False)
            self.splitter.setCollapsible(1, False)
            if self.chat_panel is not None and self.splitter.count() > 2:
                self.splitter.setCollapsible(2, True)
        except Exception:
            pass
        # 左右各半，保留 AI 面板宽度
        try:
            chat_w = self.chat_panel.width() if (self.chat_panel is not None and self.chat_panel.isVisible()) else 0
            total = max(self.splitter.width() - chat_w, 200)
            half = max(total // 2, 100)
            if self.chat_panel is not None:
                self.splitter.setSizes([half, half, chat_w])
            else:
                self.splitter.setSizes([half, half])
        except Exception:
            pass
        if hasattr(self, 'split_view_btn'):
            self.split_view_btn.setChecked(True)
        self._refresh_context_actions()

    def _enter_split_view(self):
        """把当前标签从左侧标签组移动到右侧标签组（含其嵌入内容、历史与状态）。"""
        cur = self.tab_widget.currentIndex()
        if cur < 0:
            return
        content = self.content_stack.widget(cur)
        if content is None:
            return
        title = self.tab_widget.tabText(cur)
        # 仅有一个标签时，先在左侧补一个默认标签，避免移走后左侧空白
        if self.tab_widget.count() < 2:
            self.add_new_tab()
            if self.tab_widget.count() < 2:
                show_toast(self, tr("分屏失败"), tr("无法创建用于左侧的新标签页。"), level="warning", duration=2500)
                return
        # 重新计算被移动标签的当前索引（content_stack 与 tab_widget 索引保持一致）
        idx = self.content_stack.indexOf(content)
        if idx < 0:
            return
        # 先归还单屏停靠的地址栏，再从左侧分离（先 content_stack 再 tab_widget，保持索引同步）
        self._undock_single_pathbar(content)
        self.content_stack.removeWidget(content)
        _remove_tab_and_page(self.tab_widget, idx)
        # 显示右侧分屏 UI 布局（加入分割器并设置尺寸）
        self._activate_split_layout()
        # 放入右侧标签组（占位标签 + 实际内容，索引保持同步）
        self.split_content_stack.addWidget(content)
        new_idx = self.split_tab_widget.addTab(QWidget(), title)
        self.split_tab_widget.setCurrentIndex(new_idx)
        try:
            content.set_refresh_active(True)
        except Exception:
            pass
        self._active_pane = content
        # 持久化分屏状态，确保重启/崩溃后可恢复
        self._schedule_session_snapshot()
        key = _hotkey_text(self.config, 'split_view')
        show_toast(self, tr("分屏对比"), tr("已将当前标签移到右侧。再次按 {} 合并回左侧。").format(key) if key
                   else tr("已将当前标签移到右侧。"), level="info", duration=2000)

    def _merge_split_back(self):
        """把右侧标签组中的标签全部移回左侧标签组并关闭分屏（静默，供关闭流程复用）。"""
        stw = getattr(self, 'split_tab_widget', None)
        scs = getattr(self, 'split_content_stack', None)
        if stw is None or scs is None:
            self._teardown_split_group()
            return
        last_idx = -1
        while stw.count() > 0:
            content = scs.widget(0)
            title = stw.tabText(0)
            _remove_tab_and_page(stw, 0)
            if content is None:
                continue
            scs.removeWidget(content)
            self.content_stack.addWidget(content)
            last_idx = self.tab_widget.addTab(QWidget(), title)
        if last_idx >= 0:
            self.tab_widget.setCurrentIndex(last_idx)
        self._teardown_split_group()
        # 合并回左侧后持久化，清除已保存的分屏状态
        self._schedule_session_snapshot()

    def _teardown_split_group(self):
        """收起右侧标签组：隐藏右侧独立面板，恢复单屏 Chrome 布局（标签↔地址→书签→文件）。"""
        self._split_active = False
        self._update_tab_bar_height()
        if getattr(self, '_sync_browse', False):
            self._set_sync_browse(False)
        stw = getattr(self, 'split_tab_widget', None)
        scs = getattr(self, 'split_content_stack', None)
        right_pane = getattr(self, '_right_pane_widget', None)
        if stw is not None:
            stw.setVisible(False)
            stw.setMinimumWidth(0)
            stw.setMaximumWidth(16777215)
        if scs is not None:
            scs.setVisible(False)
        if right_pane is not None:
            right_pane.setVisible(False)
            try:
                right_pane.setParent(None)  # 从分割器移除，恢复 [left_pane, chat_panel] 布局
            except Exception:
                pass
        elif scs is not None:
            try:
                scs.setParent(None)
            except Exception:
                pass
        self._sync_bookmark_bar_placement()
        self._sync_single_pane_pathbar()
        self._active_pane = None
        # 恢复 splitter 折叠属性：左侧面板(0) 不可折叠，AI 面板(1) 可折叠
        self._update_active_pane_indicator()
        try:
            self.splitter.setCollapsible(0, False)
            if self.splitter.count() > 1:
                self.splitter.setCollapsible(1, True)
        except Exception:
            pass
        try:
            chat_w = self.chat_panel.width() if (self.chat_panel is not None and self.chat_panel.isVisible()) else 0
            total = max(self.splitter.width() - chat_w, 200)
            self.splitter.setSizes([total, chat_w])
        except Exception:
            pass
        if hasattr(self, 'split_view_btn'):
            self.split_view_btn.setChecked(False)

    def _update_window_title(self, current_path: str = None):
        """根据当前状态更新窗口标题。
        当处于恢复状态时，在标题中附加“窗口恢复中”。
        """
        base_title = f"TabEx v{APP_VERSION}"
        title = base_title
        if self.is_restoring:
            title = tr("{} - 窗口恢复中").format(title)
        try:
            self.setWindowTitle(title)
        except Exception:
            pass


    @pyqtSlot()
    @pyqtSlot(str)
    @pyqtSlot(str, bool)
    def add_new_tab(self, path="", is_shell=False, select_file=None, target_tabwidget=None, activate=True,
                    bookmark_group_color=None, bookmark_source_node_id=None,
                    tab_group_separator_after=False, tab_group_separator_color="", tab_group_separator_name="",
                    tab_group_name="", tab_group_collapsed=False):
        # 默认新建标签页为“此电脑”
        if not path:
            path = 'shell:MyComputerFolder'
            is_shell = True
        
        tab_widget, content_stack, _is_right = self._resolve_group(target_tabwidget)

        try:
            # activate=False（会话恢复用）：延迟首次导航到该标签首次可见时，避免启动瞬间
            # 大量 IExplorerBrowser 同时创建/导航导致的 CPU 洪峰。
            tab = FileExplorerTab(self, path, is_shell=is_shell, select_file=select_file,
                                  defer_nav=(not activate))
        except Exception as e:
            debug_print(f"[MainWindow] Failed to create embedded explorer tab for '{path}': {e}")
            try:
                if path:
                    launch_detached(['explorer.exe', path])
            except Exception as open_error:
                debug_print(f"[MainWindow] Fallback explorer launch failed for '{path}': {open_error}")
            show_toast(self, tr("打开失败"), tr("无法嵌入该窗口，已尝试用系统资源管理器打开。\n{}").format(e), level="error", duration=3500)
            return -1
        tab.is_pinned = False
        tab.bookmark_group_color = bookmark_group_color or ""
        tab.bookmark_source_node_id = str(bookmark_source_node_id or "")
        tab.tab_group_separator_after = bool(tab_group_separator_after)
        tab.tab_group_separator_color = str(tab_group_separator_color or "")
        tab.tab_group_separator_name = str(tab_group_separator_name or "")
        tab.tab_group_name = str(tab_group_name or "")
        tab.tab_group_collapsed = bool(tab_group_collapsed)
        
        # 同时添加到 tab_widget（占位标签）和 content_stack（实际内容）
        content_stack.addWidget(tab)
        tab_index = tab_widget.addTab(QWidget(), "")
        if getattr(self, '_restoring_tab_batch', False):
            if activate:
                tab_widget.setCurrentIndex(tab_index)
            return tab_index

        # 启动恢复时也立即用统一逻辑生成短标题，避免显示全路径。
        try:
            tab.update_tab_title()
        except Exception:
            pass
        
        # activate=True：切到该标签（触发 showEvent → 首次导航）。
        # activate=False：不激活，标签保持隐藏，其导航延迟到用户首次切过去（懒加载）。
        if activate:
            tab_widget.setCurrentIndex(tab_index)

        self._apply_tab_group_color(tab_widget, tab_index, tab)
        self._apply_tab_grouping_for_pane(tab_widget)
        if getattr(tab, 'bookmark_group_color', ''):
            try:
                self.populate_bookmark_bar_menu()
            except Exception:
                pass
        
        # 更新导航按钮状态（确保新标签页的按钮状态正确）
        self.update_navigation_buttons()

        self._schedule_session_snapshot()
        
        return tab_index


    def close_tab(self, index, target_tabwidget=None):
        tab_widget, content_stack, is_right = self._resolve_group(target_tabwidget)
        if not is_right and tab_widget.count() == 1:
            panel = getattr(self, '_file_task_panel', None)
            if panel and panel.has_running_tasks():
                self.show_file_tasks()
                return
        tab = content_stack.widget(index) if (content_stack and 0 <= index < content_stack.count()) else None
        closed_group_color = str(getattr(tab, 'bookmark_group_color', '') or '').strip()
        if tab and hasattr(tab, 'cleanup'):
            try:
                tab.cleanup()
            except Exception as e:
                debug_print(f"[ClosedTabs] Tab cleanup failed: {e}")
        if tab and hasattr(tab, 'set_refresh_active'):
            try:
                tab.set_refresh_active(False)
            except Exception:
                pass
        
        # 调试：打印标签页信息
        debug_print(f"[ClosedTabs] Closing tab at index {index}")
        debug_print(f"[ClosedTabs] Tab type: {type(tab)}")
        debug_print(f"[ClosedTabs] Has current_path: {hasattr(tab, 'current_path')}")
        if hasattr(tab, 'current_path'):
            debug_print(f"[ClosedTabs] current_path value: {tab.current_path}")
        
        # 保存到关闭历史（在移除之前）
        if hasattr(tab, 'current_path') and tab.current_path:
            tab_info = {
                'path': tab.current_path,
                'title': tab_widget.tabText(index),
                'is_shell': tab.current_path.startswith('shell:') if hasattr(tab, 'current_path') else False
            }
            # 添加到历史列表开头
            self.closed_tabs_history.insert(0, tab_info)
            # 限制历史数量
            if len(self.closed_tabs_history) > self.max_closed_tabs_history:
                self.closed_tabs_history = self.closed_tabs_history[:self.max_closed_tabs_history]
            debug_print(f"[ClosedTabs] Saved to history: {tab_info['path']}, total history: {len(self.closed_tabs_history)}")
            
            # 更新恢复按钮状态
            if hasattr(self, 'reopen_tab_button'):
                self.reopen_tab_button.setEnabled(True)
        else:
            debug_print(f"[ClosedTabs] Not saved - no valid current_path")
        
        # 如果是固定标签页，关闭时自动移除固定
        if hasattr(tab, 'is_pinned') and tab.is_pinned:
            tab.is_pinned = False
            self.save_pinned_tabs()
        if tab_widget.count() > 1:
            # 先从 content_stack 移除（这样 on_tab_changed 触发时两者已同步）
            if content_stack is not None and index < content_stack.count():
                widget = content_stack.widget(index)
                if hasattr(self, '_undock_single_pathbar'):
                    self._undock_single_pathbar(widget)
                content_stack.removeWidget(widget)
                if widget:
                    widget.deleteLater()
            _remove_tab_and_page(tab_widget, index)
            self._apply_tab_grouping_for_pane(tab_widget)
            self._schedule_session_snapshot()
        else:
            # 该组仅剩一个标签
            if is_right:
                # 关闭右侧分屏组的最后一个标签 → 折叠分屏，回到单组
                if content_stack is not None and index < content_stack.count():
                    widget = content_stack.widget(index)
                    if hasattr(self, '_undock_single_pathbar'):
                        self._undock_single_pathbar(widget)
                    content_stack.removeWidget(widget)
                    if widget:
                        widget.deleteLater()
                _remove_tab_and_page(tab_widget, index)
                self._teardown_split_group()
                self._apply_tab_grouping_for_pane(self.tab_widget)
                self._schedule_session_snapshot()
            else:
                self.close()

        if closed_group_color:
            try:
                self.populate_bookmark_bar_menu()
            except Exception:
                pass


    def close_current_tab(self):
        # 作用于活动面板所属组：在右侧分屏操作时关闭右侧当前标签，而非总是左侧
        tw = self.get_active_group_tabwidget()
        self.close_tab(tw.currentIndex(), target_tabwidget=tw)
    
    def reopen_closed_tab(self):
        """恢复最近关闭的标签页"""
        if not self.closed_tabs_history:
            debug_print("[ClosedTabs] No closed tabs to restore")
            return
        
        # 取出最近关闭的标签页
        tab_info = self.closed_tabs_history.pop(0)
        debug_print(f"[ClosedTabs] Restoring tab: {tab_info['path']}, remaining history: {len(self.closed_tabs_history)}")
        
        # 重新打开标签页（作用于活动面板所属组，右侧分屏操作时恢复到右侧）
        self.add_new_tab(tab_info['path'], is_shell=tab_info.get('is_shell', False),
                         target_tabwidget=self.get_active_group_tabwidget())
        
        # 更新恢复按钮状态
        if hasattr(self, 'reopen_tab_button'):
            self.reopen_tab_button.setEnabled(len(self.closed_tabs_history) > 0)

    def _deferred_on_tab_changed(self, index):
        """延后重试 tab/content_stack 同步，规避启动期短暂初始化竞态。"""
        self._tab_sync_retry_pending = False
        try:
            if self.tab_widget.currentIndex() != index:
                return
        except Exception:
            return
        self.on_tab_changed(index)

    def on_tab_changed(self, index):
        if index >= 0:
            # 调试信息：检查同步状态
            debug_print(f"[TabSwitch] Tab changed to index {index}")
            if hasattr(self, 'content_stack'):
                debug_print(f"[TabSwitch] content_stack has {self.content_stack.count()} widgets, tab_widget has {self.tab_widget.count()} tabs")

            # 同步 content_stack 的显示（拖拽期间也需要保持同步）
            if hasattr(self, 'content_stack') and index < self.content_stack.count():
                self._tab_sync_retry_attempts = 0
                started = time.monotonic()
                self.content_stack.setCurrentIndex(index)
                debug_print(f"[Performance] tab view switch took {(time.monotonic() - started) * 1000:.0f}ms")
                debug_print(f"[TabSwitch] Set content_stack to index {index}")
            else:
                attempts = int(getattr(self, '_tab_sync_retry_attempts', 0))
                pending = bool(getattr(self, '_tab_sync_retry_pending', False))
                if attempts < 3 and not pending:
                    self._tab_sync_retry_attempts = attempts + 1
                    self._tab_sync_retry_pending = True
                    debug_print(
                        f"[TabSwitch] content_stack not ready (retry {self._tab_sync_retry_attempts}/3), "
                        f"deferring sync for index {index}"
                    )
                    QTimer.singleShot(60, lambda idx=index: self._deferred_on_tab_changed(idx))
                else:
                    debug_print(
                        f"[TabSwitch] WARNING: Cannot sync - content_stack count is "
                        f"{self.content_stack.count() if hasattr(self, 'content_stack') else 'N/A'}"
                    )
                return

            # 拖拽进行中：仅同步 content_stack，跳过一切重型操作，等拖拽结束后统一执行
            if getattr(self, '_tab_drag_in_progress', False):
                return
            self._reveal_hidden_current_tab(self.tab_widget, index)

            # 切换标签页后重置“活动面板”为当前标签，避免快捷键仍指向旧分屏/旧标签
            self._active_pane = None

            # 仅当前可见标签保持高频刷新；后台标签暂停轮询并仅记录脏状态
            for i in range(self.tab_widget.count()):
                tab_item = self.get_tab_widget(i)
                if tab_item and hasattr(tab_item, 'set_refresh_active'):
                    try:
                        tab_item.set_refresh_active(i == index)
                    except Exception:
                        pass
            
            # 切换标签后立即把资源占用刷到新活动标签的标签上（若功能开启）
            self._update_resource_usage_display()

            # 从 content_stack 获取实际的标签页内容
            tab = self.content_stack.widget(index) if hasattr(self, 'content_stack') else self.tab_widget.widget(index)
            if hasattr(tab, 'current_path'):
                current_path = str(getattr(tab, 'current_path', '') or '')
                source_id = str(getattr(tab, 'bookmark_source_node_id', '') or '').strip()
                if source_id:
                    self._last_bookmark_node_id = source_id
                    debug_print(f"[GroupInsert] Active tab carries bookmark source id={source_id}")
                elif current_path:
                    children = self._get_bookmark_bar_children()
                    _anchor, matched = self._find_bookmark_anchor_from_path(current_path, children)
                    matched_id = matched.get('id') if isinstance(matched, dict) else ''
                    if matched_id:
                        tab.bookmark_source_node_id = str(matched_id)
                        self._last_bookmark_node_id = str(matched_id)
                        debug_print(
                            f"[GroupInsert] Active tab path matched bookmark id={matched_id}, "
                            f"path='{current_path}'"
                        )
                # 切换标签时强制刷新该标签路径栏，避免显示上一个标签路径
                try:
                    if hasattr(tab, 'path_bar') and tab.path_bar:
                        try:
                            tab.path_bar.exit_edit_mode()
                        except Exception:
                            pass
                        tab.path_bar.set_path(tab.current_path)
                except Exception:
                    pass
                # 统一通过内部方法更新窗口标题（可带“窗口恢复中”标记）
                self._update_window_title(tab.current_path)
            # 更新导航按钮状态
            self.update_navigation_buttons()
            # 同步 AI 聊天面板的当前目录提示
            self.update_chat_context()
            self._schedule_session_snapshot()
        
        # 选中/非选中标签样式统一由创建时的共享样式表控制（左右两组一致，淡黄色选中）。
        # 此处不再每次切换重设左侧样式，避免与右侧分屏组样式分叉，并省去每次切换的重绘开销。


    def dragEnterEvent(self, event):
        """主窗口拖拽进入事件"""
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            debug_print("[DEBUG] MainWindow: Drag enter accepted")
        else:
            event.ignore()
    
    def dragMoveEvent(self, event):
        """主窗口拖拽移动事件"""
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()
    
    def dropEvent(self, event):
        """主窗口拖拽释放事件"""
        if event.mimeData().hasUrls():
            urls = event.mimeData().urls()
            debug_print(f"[DEBUG] MainWindow: Drop event, urls count: {len(urls)}")
            
            for url in urls:
                path = None
                # 尝试获取本地文件路径
                if url.isLocalFile():
                    path = url.toLocalFile()
                else:
                    # 尝试从 URL 字符串中提取路径（支持网络路径）
                    url_str = url.toString()
                    if url_str.startswith('file:///'):
                        from urllib.parse import unquote
                        path = unquote(url_str[8:])
                        if os.name == 'nt' and path.startswith('/'):
                            path = path[1:]
                    elif url_str.startswith('file://'):
                        from urllib.parse import unquote
                        # 网络路径 file://server/share
                        path = '\\\\' + unquote(url_str[7:]).replace('/', '\\')
                
                if path and os.path.exists(path):
                    debug_print(f"[DEBUG] MainWindow: Processing dropped path: {path}")
                    if os.path.isdir(path):
                        # 如果是文件夹，打开新标签页
                        self.add_new_tab(path)
                    elif os.path.isfile(path):
                        # 如果是文件，打开其所在文件夹
                        folder = os.path.dirname(path)
                        self.add_new_tab(folder)
            event.acceptProposedAction()
        else:
            event.ignore()
    
    def toggle_maximize(self):
        """切换最大化/还原窗口"""
        if self.isMaximized():
            self.showNormal()
        else:
            self.showMaximized()
    
    def mousePressEvent(self, event):
        """鼠标按下事件"""
        # 处理菜单栏的右键点击
        if event.button() == Qt.RightButton:
            menubar = self.menu_bar
            menubar_rect = menubar.geometry()
            
            # 检查点击是否在菜单栏区域
            if menubar_rect.contains(event.pos()):
                # 转换为menubar的局部坐标
                local_pos = menubar.mapFrom(self, event.pos())
                action = menubar.actionAt(local_pos)
                
                debug_print(f"[DEBUG] MenuBar right click at {local_pos}, action: {action}")
                
                if action and hasattr(self, 'bookmark_actions') and action in self.bookmark_actions:
                    node = self.bookmark_actions[action]
                    bookmark_id = node.get('id')
                    bookmark_name = node.get('name', '')
                    
                    debug_print(f"[DEBUG] Found bookmark: {bookmark_name} (ID: {bookmark_id})")
                    
                    if not is_builtin_bookmark(node):
                        global_pos = event.globalPos()
                        debug_print(f"[DEBUG] Showing context menu at: {global_pos}")
                        self.show_bookmark_context_menu(global_pos, bookmark_id, bookmark_name)
                        event.accept()
                        return
                else:
                    debug_print(f"[DEBUG] No bookmark action found")
        
        super().mousePressEvent(event)
    

    
    def nativeEvent(self, eventType, message):
        """处理 Windows 原生事件"""
        try:
            if eventType in (b"windows_generic_MSG", "windows_generic_MSG", b"windows_dispatcher_MSG", "windows_dispatcher_MSG"):
                from ctypes import wintypes, cast, POINTER
                import ctypes
                
                msg = cast(int(message), POINTER(wintypes.MSG)).contents

                # WM_SETTINGCHANGE：可能是 Windows 深浅色切换，去抖后重新读取
                if msg.message == 0x001A:
                    self._schedule_system_theme_check()
                # WM_SYSCOMMAND：从最小化恢复时设置 restore guard（抑制 IEB 虚假导航）
                if msg.message == 0x0112:  # WM_SYSCOMMAND
                    command = msg.wParam & 0xFFF0
                    SC_RESTORE = 0xF120
                    if command == SC_RESTORE and self.isMinimized():
                        self._set_restore_nav_guard()
        except Exception:
            pass
        
        return super().nativeEvent(eventType, message)
    
    def changeEvent(self, event):
        """窗口状态变化事件"""
        if event.type() == event.WindowStateChange:
            was_minimized = bool(event.oldState() & Qt.WindowMinimized)
            now_minimized = bool(self.windowState() & Qt.WindowMinimized)

            # 最小化：暂停各组当前标签的目录轮询与 COM 路径同步，期间变化只记为待刷新
            if now_minimized and not was_minimized:
                self._pause_visible_tabs_for_minimize()
            # 从最小化恢复：重新武装当前标签的刷新与路径同步（安全网）
            if was_minimized and not now_minimized:
                self._resume_tabs_after_minimize()
                QTimer.singleShot(0, lambda: self._reactivate_current_tab_refresh(rebuild_pathbar=True))
        
        super().changeEvent(event)

    def _pause_visible_tabs_for_minimize(self):
        paused = []
        for tab_widget, content_stack in self._all_groups():
            tab = content_stack.widget(tab_widget.currentIndex()) if content_stack is not None else None
            if tab is not None and getattr(tab, '_refresh_active', False) and hasattr(tab, 'set_refresh_active'):
                try:
                    tab.set_refresh_active(False)
                    paused.append(tab)
                except Exception:
                    pass
        self._minimize_paused_tabs = paused
        if paused:
            debug_print(f"[Minimize] Paused refresh for {len(paused)} visible tab(s)")

    def _resume_tabs_after_minimize(self):
        paused, self._minimize_paused_tabs = getattr(self, '_minimize_paused_tabs', []), []
        for tab_widget, content_stack in self._all_groups():
            tab = content_stack.widget(tab_widget.currentIndex()) if content_stack is not None else None
            # 只恢复仍是本组当前标签的标签；期间被关闭或切走的不再激活
            if tab is not None and any(tab is item for item in paused):
                try:
                    tab.set_refresh_active(True)
                except Exception:
                    pass




    def event(self, event):
        """处理窗口事件"""
        if event.type() == event.WindowActivate:
            # 安全网：窗口重新激活时，若当前标签刷新被瞬态停掉则重新武装（健康时为空操作）
            self._reactivate_current_tab_refresh(rebuild_pathbar=False)
        
        return super().event(event)
    

    def _reactivate_current_tab_refresh(self, rebuild_pathbar=False):
        """窗口恢复/重新激活时的刷新自愈安全网。

        根因：set_refresh_active(True)（武装目录轮询/保活路径同步/消费待刷新）仅在
        on_tab_changed 与 close_tab 被调用，没有任何路径在窗口恢复/激活时重新武装当前
        标签。若可见标签的刷新定时器被某个瞬态停掉而标签索引未变化，就会出现“路径栏不
        更新、文件夹不刷新，需手动 resize/切标签才恢复”。此方法把该手动恢复自动化。

        健康时（刷新仍在运行）为空操作；仅在检测到确实失活时才重新武装并补一次刷新。
        """
        try:
            tab = self.get_current_tab_widget()
            if not tab:
                return
            current_path = getattr(tab, 'current_path', '') or ''
            is_slow = False
            try:
                is_slow = bool(tab._is_slow_path(current_path)) if current_path else False
            except Exception:
                is_slow = False
            poll = getattr(tab, 'dir_poll_timer', None)
            # 仅在真正失活时才重新武装：标签自认后台，或普通路径的目录轮询已停。
            # 慢速路径（OneDrive/网络）本就不启动目录轮询，不应误判为失活。
            needs_rearm = (
                not getattr(tab, '_refresh_active', False)
                or (poll is not None and not poll.isActive() and not is_slow)
            )
            if needs_rearm and hasattr(tab, 'set_refresh_active'):
                tab.set_refresh_active(True)
                if hasattr(tab, '_request_refresh'):
                    tab._request_refresh(reason="window_reactivate")
                debug_print("[Reactivate] Re-armed current tab refresh after window activation")

            if rebuild_pathbar:
                pb = getattr(tab, 'path_bar', None)
                if pb and current_path:
                    try:
                        if not getattr(pb, '_in_edit', False):
                            pb.set_path(current_path)
                    except Exception:
                        pass
        except Exception as e:
            debug_print(f"[Reactivate] failed: {e}")

    def _apply_window_palettes(self):
        """主窗口与主容器的窗口底色（填充边框与内容之间的缝隙）随主题变化。"""
        from PyQt5.QtGui import QPalette
        for widget in (self, getattr(self, '_main_container', None)):
            if widget is not None:
                palette = widget.palette()
                palette.setColor(QPalette.Window, _theme.qcolor('editor-bg'))
                widget.setPalette(palette)

    def _schedule_system_theme_check(self):
        if _theme.normalize_mode(self.config.get("theme")) != 'system':
            return
        if getattr(self, '_theme_preview_active', False):
            return  # 预览主题时的配色广播来自本进程，不能把预览切回系统主题
        timer = getattr(self, '_system_theme_timer', None)
        if timer is None:
            timer = self._system_theme_timer = QTimer(self)
            timer.setSingleShot(True)
            timer.timeout.connect(self.apply_theme_config)
        timer.start(400)

    def apply_theme_config(self, force_refresh=False):
        """按配置应用颜色主题（跟随系统时按 Windows 应用模式）；与当前一致且不强制刷新时不做任何事。

        force_refresh：主题已在预览中切好时，仍补做重建 Shell 视图等收尾。"""
        if not _theme.set_theme(self.config.get("theme", "system")) and not force_refresh:
            return False
        self._apply_window_palettes()
        self.apply_tab_group_markers_config()
        chat_panel = getattr(self, 'chat_panel', None)
        if chat_panel is not None:
            chat_panel.apply_theme()
        for _tabs, stack in self._all_groups():
            for index in range(stack.count()):
                pane = stack.widget(index)
                if hasattr(pane, '_git_status_cache'):
                    pane._git_status_cache = None  # 缓存的 Git 摘要带旧配色
        for pane in (self.get_current_tab_widget(), self.get_active_pane()):
            if pane is not None and hasattr(pane, 'update_explorer_status'):
                pane.update_explorer_status()
        self._update_resource_usage_display()
        self._rebuild_shell_views_for_theme()
        return True

    def _rebuild_shell_views_for_theme(self):
        """重建配色与当前主题不符的资源管理器视图；有 Shell 文件操作进度窗口时稍后再试，避免打断复制。"""
        if _shell_file_operation_window_open():
            QTimer.singleShot(2000, self._rebuild_shell_views_for_theme)
            return
        for _tabs, stack in self._all_groups():
            for index in range(stack.count()):
                pane = stack.widget(index)
                if hasattr(pane, 'rebuild_shell_view'):
                    pane.rebuild_shell_view()

    def setup_shortcuts(self):
        """设置全局快捷键（现在使用轮询方式，不再使用QShortcut）"""
        # QShortcut 被 QAxWidget 拦截，所以现在使用定时器轮询方式
        # 保留此方法以便将来扩展或备用
        self.shortcuts = []
    
    def refresh_current_tab(self):
        """刷新当前标签页"""
        current_tab = self.get_active_pane()
        if hasattr(current_tab, 'current_path'):
            current_tab.navigate_to(current_tab.current_path, 
                                  is_shell=current_tab.current_path.startswith('shell:'))
    
    def add_current_tab_bookmark(self):
        """添加当前标签页到书签"""
        current_tab = self.get_active_pane()
        if current_tab:
            self.add_tab_bookmark(current_tab)

    def copy_selected_filename(self, mode="filename"):
        """
        复制当前选中文件名或路径+文件名到剪贴板并提示。
        mode: "filename" 只拷贝文件名，"path" 拷贝全路径+文件名。
        """
        current_tab = self.get_active_pane()

        def _has_selection(tab):
            if not tab:
                return False
            try:
                if hasattr(tab, '_get_selected_paths'):
                    return bool(tab._get_selected_paths())
            except Exception:
                return False
            return False

        # 某些焦点切换场景下 active pane 可能晚于真实选中区域，
        # 此时回退到当前可见标签页，避免误报“未选中文件”。
        if not _has_selection(current_tab):
            cur_tab = self.get_current_tab_widget()
            if cur_tab is not current_tab and _has_selection(cur_tab):
                current_tab = cur_tab

        names = []
        if current_tab and hasattr(current_tab, 'get_selected_filenames'):
            names = current_tab.get_selected_filenames()
        if (not names) and current_tab and hasattr(current_tab, '_get_selected_paths'):
            try:
                sel_paths = current_tab._get_selected_paths()
                sel_paths = [p for p in (sel_paths or []) if p]
                names = [os.path.basename(p.rstrip('\\/')) for p in sel_paths if os.path.basename(p.rstrip('\\/'))]
            except Exception:
                names = []
        from PyQt5.QtWidgets import QApplication
        if names:
            if mode == "path":
                # 拷贝全路径+文件名，使用设置中定义的分隔符
                separator = self.config.get("breadcrumb_copy_separator", "/")
                # 获取当前路径，并用设置的分隔符替换所有反斜杠和正斜杠
                current_path = current_tab.current_path.replace("\\", "/").replace("/", separator)
                full_paths = [f"{current_path}{separator}{name}" for name in names]
                text = ", ".join(full_paths)
                QApplication.clipboard().setText(text)
                if len(full_paths) == 1:
                    show_toast(self, tr("复制成功"), tr("路径: {}").format(full_paths[0]), level="info")
                else:
                    show_toast(self, tr("复制成功"), tr("已复制 {} 个路径").format(len(full_paths)), level="info")
            else:
                # 只拷贝文件名
                filenames_text = ", ".join(names)
                QApplication.clipboard().setText(filenames_text)
                if len(names) == 1:
                    show_toast(self, tr("复制成功"), tr("文件名: {}").format(names[0]), level="info")
                else:
                    show_toast(self, tr("复制成功"), tr("已复制 {} 个文件名").format(len(names)), level="info")
        else:
            # 未选中文件时，复制路径栏地址，按设置分隔符
            separator = self.config.get("breadcrumb_copy_separator", "/")
            # 获取当前tab的path_bar
            path_bar = None
            if current_tab and hasattr(current_tab, 'path_bar'):
                path_bar = current_tab.path_bar
            elif hasattr(self, 'path_bar'):
                path_bar = self.path_bar
            if path_bar and hasattr(path_bar, 'get_path_for_copy'):
                path_text = path_bar.get_path_for_copy(separator)
                QApplication.clipboard().setText(path_text)
                show_toast(self, tr("复制成功"), tr("路径: {}").format(path_text), level="info")
            else:
                show_toast(self, tr("提示"), tr("未选中文件，也无法获取路径栏地址"), level="warning")

    def quick_copy_selected_items_for_background_paste(self):
        """Alt+C：复制当前选中项到 TabEx 内部剪贴板（用于 Alt+V 后台粘贴）。"""
        current_tab = self.get_active_pane()
        if not current_tab or not hasattr(current_tab, '_get_selected_paths'):
            show_toast(self, tr("提示"), tr("当前标签不支持快速复制"), level="warning")
            return

        generation = getattr(self, '_quick_copy_generation', 0) + 1
        self._quick_copy_generation = generation

        def selected(paths):
            if generation != self._quick_copy_generation:
                return
            paths = [p for p in (paths or []) if p and os.path.exists(p)]
            if not paths:
                show_toast(self, tr("提示"), tr("请先选择要复制的文件或文件夹"), level="warning")
                return
            self._quick_clipboard_paths = list(paths)
            self._quick_clipboard_mode = 'copy'
            key = _hotkey_text(self.config, 'quick_paste')
            show_toast(self, tr("复制"), tr("已复制 {} 项，按 {} 粘贴到当前目录").format(len(paths), key) if key
                       else tr("已复制 {} 项").format(len(paths)), level="info")

        _request_live_tab_selection(self, current_tab, selected)

    def quick_paste_to_current_directory(self):
        """Alt+V：将 TabEx 内部剪贴板的内容后台复制到当前目录。"""
        paths = list(getattr(self, '_quick_clipboard_paths', []) or [])
        if not paths:
            key = _hotkey_text(self.config, 'quick_copy')
            show_toast(self, tr("提示"), tr("内部剪贴板为空，请先按 {} 复制").format(key) if key
                       else tr("内部剪贴板为空"), level="warning")
            return

        current_tab = self.get_active_pane()
        if not current_tab or not hasattr(current_tab, '_run_file_batch_op'):
            show_toast(self, tr("提示"), tr("当前标签不支持快速粘贴"), level="warning")
            return

        dst_dir = getattr(current_tab, 'current_path', '')
        if not dst_dir or dst_dir.startswith(('shell:', '::')):
            show_toast(self, tr("提示"), tr("当前目录无效，无法粘贴"), level="warning")
            return

        alive_paths = [p for p in paths if p and os.path.exists(p)]
        if not alive_paths:
            key = _hotkey_text(self.config, 'quick_copy')
            show_toast(self, tr("提示"), tr("源文件不存在，请重新按 {} 复制").format(key) if key
                       else tr("源文件不存在"), level="warning")
            return

        conflict_actions = MainWindow._resolve_conflicts(self, alive_paths, dst_dir, current_tab, 'copy')
        if conflict_actions is None:
            return
        current_tab._run_file_batch_op('copy', alive_paths, dst_dir, conflict_actions=conflict_actions)

    def _resolve_conflicts(self, paths, dst_dir, target_tab, operation):
        """同名冲突时弹出处理对话框。返回 {来源: 处理方式}；用户取消或全部跳过时返回 None。

        慢盘（网络盘 / OneDrive）上逐项探测会阻塞界面，直接沿用自动重命名。"""
        is_slow = getattr(target_tab, '_is_slow_path', None)
        if is_slow is not None and is_slow(dst_dir):
            return {}
        conflicts = _find_copy_conflicts(paths, dst_dir)
        if not conflicts:
            return {}
        dialog = CopyConflictDialog(conflicts, dst_dir, self, operation=operation)
        accepted = dialog.exec_() == QDialog.Accepted
        actions = dialog.actions()
        dialog.deleteLater()
        self._guard_shortcuts_after_modal()
        if not accepted:
            return None
        if all(actions.get(path) == 'skip' for path in paths):
            show_toast(self, tr("提示"), tr("所有项目均已跳过"), level="info")
            return None
        return actions

    def quick_delete_selected_items(self):
        """确认后强制删除选中项。"""
        from PyQt5.QtWidgets import QMessageBox
        tab = self.get_active_pane()
        if tab is None or not hasattr(tab, '_get_selected_paths'):
            return

        def selected(paths):
            paths = [path for path in (paths or []) if isinstance(path, str) and os.path.isabs(path)
                     and not path.startswith(('shell:', '::'))]
            if not paths:
                return
            message = tr('选中的文件将永久删除，不进入回收站，无法撤销。是否继续？')
            message += '\n\n' + tr('可能需要管理员权限，受占用的项目可能在重启后删除。')
            message += '\n\n' + '\n'.join(paths[:8])
            if len(paths) > 8:
                message += f'\n… ({len(paths)})'
            try:
                confirmed = QMessageBox.warning(self, tr('强制删除'), message,
                                                QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            finally:
                self._guard_shortcuts_after_modal()
            if confirmed == QMessageBox.Yes:
                tab._run_file_batch_op('force_delete', paths)

        _request_live_tab_selection(self, tab, selected)

    def swap_selected_filenames(self):
        from PyQt5.QtWidgets import QMessageBox
        tab = self.get_active_pane()

        def selected(paths):
            try:
                plan = _plan_swap_filenames(paths)
                if not plan:
                    show_toast(self, tr("提示"), tr("无变化"), level="info")
                    return
                message = '\n\n'.join(f"{source}\n→ {target}" for source, target in plan.items())
                try:
                    confirmed = QMessageBox.question(
                        self, tr("互换文件名"), tr("确认互换以下文件名，保留各自的扩展名？") + '\n\n' + message,
                        QMessageBox.Yes | QMessageBox.No, QMessageBox.No) == QMessageBox.Yes
                finally:
                    self._guard_shortcuts_after_modal()
                if confirmed:
                    _swap_filenames(list(plan))
                    self.get_file_task_panel().journal.record_swap(*list(plan))
                    key = _hotkey_text(self.config, 'undo_file_op')
                    show_toast(self, tr("互换文件名"), tr("文件名已互换"), level="info",
                               action_text=tr("撤销") + (f' ({key})' if key else ''),
                               action=lambda: self.undo_last_file_operation())
            except (OSError, ValueError) as error:
                show_toast(self, tr("重命名失败"), str(error), level="error")

        if tab and hasattr(tab, '_get_selected_paths'):
            _request_live_tab_selection(self, tab, selected)
        else:
            selected([])

    def copy_selection_to_other_pane(self):
        self._transfer_selection_to_other_pane('copy')

    def move_selection_to_other_pane(self):
        self._transfer_selection_to_other_pane('move')

    def _transfer_selection_to_other_pane(self, op_type):
        """分屏时把当前一侧的选中项复制/移动到另一侧当前目录（类似双栏文件管理器的 F5/F6）。"""
        split = self._get_split_pane()
        if split is None:
            show_toast(self, tr("提示"), tr('请先开启左右分屏'), level="warning")
            return
        source = self.get_active_pane()
        target = self.get_current_tab_widget() if source is split else split
        if source is None or target is None or not hasattr(source, '_get_selected_paths'):
            return
        target_context = (getattr(target, 'current_path', ''),
                          getattr(target, '_snapshot_generation', 0),
                          getattr(target, '_navigation_request_id', None),
                          getattr(target, '_shell_navigation_generation', 0),
                          getattr(target, '_last_active_at', None))

        def selected(paths):
            current_target = self.get_current_tab_widget() if source is split else self._get_split_pane()
            if (self._get_split_pane() is not split or current_target is not target
                    or (getattr(target, 'current_path', ''),
                        getattr(target, '_snapshot_generation', 0),
                        getattr(target, '_navigation_request_id', None),
                        getattr(target, '_shell_navigation_generation', 0),
                        getattr(target, '_last_active_at', None)) != target_context):
                show_toast(self, tr("提示"), tr("标签或目录已更改，已取消操作"), level="warning")
                return
            paths = [p for p in (paths or []) if p and os.path.exists(p)]
            if not paths:
                show_toast(self, tr("提示"), tr("请先选择要复制的文件或文件夹"), level="warning")
                return
            dst_dir = target_context[0] or ''
            if not dst_dir or dst_dir.startswith(('shell:', '::')):
                show_toast(self, tr("提示"), tr("另一侧不是文件夹，无法复制或移动"), level="warning")
                return
            if os.path.normcase(os.path.normpath(dst_dir)) == os.path.normcase(
                    os.path.normpath(getattr(source, 'current_path', '') or '')):
                show_toast(self, tr("提示"), tr("两侧是同一个目录"), level="warning")
                return
            conflict_actions = MainWindow._resolve_conflicts(self, paths, dst_dir, target, op_type)
            if conflict_actions is None:
                return
            source._run_file_batch_op(op_type, paths, dst_dir, conflict_actions=conflict_actions)

        _request_live_tab_selection(self, source, selected)

    def undo_last_file_operation(self, entry_id=None):
        """统一撤销：复制 / 移动 / 重命名 / 回收 / 新建 / 互换文件名。

        撤销前校验文件仍是操作完成时的状态，任一项被改动则整条拒绝；被替换的旧文件从回收站还原。"""
        from .undo_journal import KIND_LABELS, plan_undo
        panel = self.get_file_task_panel()
        journal = panel.journal
        entry = journal.get(entry_id) if entry_id else journal.latest()
        if entry is None or entry.undone:
            show_toast(self, tr("提示"), tr("没有可撤销的文件操作"), level="info")
            return
        action, payload, problems = plan_undo(entry)
        if problems:
            show_toast(self, tr("无法撤销"), tr("文件已被改动：{}").format('\n'.join(problems[:5])), level="warning")
            return
        title = tr("撤销{}").format(tr(KIND_LABELS.get(entry.kind, entry.kind)))
        if action == 'rename':
            before, after = '\n'.join(payload) + '\n', '\n'.join(payload.values()) + '\n'
            description = tr("确认将以下项目恢复到原位置")
        elif action == 'recycle':
            before, after = '\n'.join(payload) + '\n', ''
            description = tr("确认将以下新建或复制的项目移入回收站")
        elif action == 'restore':
            before, after = '', '\n'.join(path for path, _since in payload) + '\n'
            description = tr("确认从回收站还原以下项目")
        else:
            before, after = '\n'.join(payload) + '\n', '\n'.join(reversed(payload)) + '\n'
            description = tr("确认把以下两个文件的名称换回来")
        if entry.replaced:
            after += ''.join(path + '\n' for path, _since in entry.replaced)
            description += tr("；被替换的 {} 个项目将从回收站还原").format(len(entry.replaced))
        if not _confirm_file_preview(self, title, description, before, after):
            return
        if journal.get(entry.id) is not entry or plan_undo(entry) != (action, payload, []):
            show_toast(self, tr('无法撤销'), tr('文件已被改动：{}').format(entry.label()), level='warning')
            return
        if action == 'swap':
            try:
                _swap_filenames(payload)
                journal.mark_undone(entry)
                show_toast(self, tr("撤销"), tr("文件名已换回"), level="success")
            except (OSError, ValueError) as error:
                show_toast(self, tr("撤销失败"), str(error), level="error")
            return
        panel.start_undo(entry, action, payload)
        self.show_file_tasks()

    def _journal_create(self, path):
        getter = getattr(self, 'get_file_task_panel', None)
        panel = getattr(self, '_file_task_panel', None) or (getter() if getter else None)
        if panel is not None:
            panel.journal.record_create(path)

    def _populate_undo_history_menu(self, menu):
        clear_menu(menu)
        entries = list(reversed(self.get_file_task_panel().journal.entries()))
        if not entries:
            action = menu.addAction(tr("没有可撤销的文件操作"))
            action.setEnabled(False)
            return
        for entry in entries[:20]:
            stamp = time.strftime('%H:%M', time.localtime(entry.created_at))
            menu.addAction(f'{stamp}  {entry.label()}',
                           lambda entry_id=entry.id: self.undo_last_file_operation(entry_id))

    def calculate_selected_folder_size(self):
        """后台统计选中项（未选中时为当前目录）的大小；统计中再次执行则取消。"""
        running = getattr(self, '_folder_size_worker', None)
        if running is not None and running.isRunning():
            running.requestInterruption()
            self._folder_size_worker = None
            self.folder_size_label.hide()
            self.folder_size_label.clear()
            show_toast(self, tr("文件夹大小"), tr("已取消计算"), level="info")
            return
        pane = self.get_active_pane()
        if pane is None:
            return
        paths = [p for p in (pane._get_selected_paths() or []) if p] if hasattr(pane, '_get_selected_paths') else []
        if not paths:
            current = getattr(pane, 'current_path', '') or ''
            if not current or current.startswith(('shell:', '::')):
                show_toast(self, tr("提示"), tr("请先选择文件夹"), level="warning")
                return
            paths = [current]
        label = os.path.basename(paths[0].rstrip('\\/')) or paths[0]
        if len(paths) > 1:
            label = tr("{} 等 {} 项").format(label, len(paths))

        def set_status(text):
            if getattr(self, '_folder_size_worker', None) is worker:
                self.folder_size_label.setText(text)
                self.folder_size_label.setToolTip(text)
                self.folder_size_label.show()

        def completed(files, folders, size, errors):
            if getattr(self, '_folder_size_worker', None) is not worker:
                return
            self._folder_size_worker = None
            self.folder_size_label.hide()
            self.folder_size_label.clear()
            text = tr("“{}”：{}（{} 个文件，{} 个文件夹）").format(label, format_file_size(size), files, folders)
            if errors:
                text += tr("，{} 项无法读取").format(len(errors))
            show_toast(self, tr("文件夹大小"), text, level="warning" if errors else "info")

        worker = FolderSizeWorker(paths, self)
        worker.progress.connect(lambda files, size: set_status(
            tr("正在计算“{}”的大小：{} 个文件，{}").format(label, files, format_file_size(size))))
        worker.completed.connect(completed)
        self._folder_size_worker = worker
        set_status(tr("正在计算“{}”的大小...").format(label))
        worker.start()
        _retain_thread_until_finished(worker)

    def quick_cancel_background_file_operation(self):
        """Alt+Q：取消当前标签页正在执行的后台复制/删除任务。"""
        current_tab = self.get_active_pane()
        if not current_tab:
            current_tab = self.get_current_tab_widget()
        if current_tab is not None and hasattr(current_tab, 'cancel_current_file_batch_op') \
                and current_tab.cancel_current_file_batch_op():
            return
        panel = getattr(self, '_file_task_panel', None)
        running = panel.running_records() if panel is not None else []
        if running:
            panel.cancel_records(running[-1:])
            show_toast(self, tr("提示"), tr("已发送取消请求，正在尽快停止..."), level="info", duration=1800)
            return
        show_toast(self, tr("提示"), tr("当前没有可取消的后台复制/删除任务"), level="info")

    def quick_find_in_current_directory(self):
        """通过关键字快速检索当前目录下的文件或文件夹名，并在当前目录中选中目标。"""
        previous = getattr(self, '_quick_find_worker', None)
        if previous is not None and previous.isRunning():
            previous.requestInterruption()
            show_toast(self, tr("提示"), tr("正在取消上一次检索，请稍后重试"), level="info")
            return
        current_tab = self.get_active_pane()
        if not current_tab or not hasattr(current_tab, 'current_path'):
            show_toast(self, tr("提示"), tr("当前没有可用的标签页路径"), level="warning")
            return

        search_root = current_tab.current_path
        if not isinstance(search_root, str) or not search_root or search_root.startswith('shell:') or '::' in search_root:
            show_toast(self, tr("提示"), tr("当前路径不支持快捷检索"), level="warning")
            return
        keyword, ok = QInputDialog.getText(self, tr("快捷定位"), tr("请输入要检索的文件或文件夹关键字："))
        self._guard_shortcuts_after_modal()
        if not ok:
            return

        keyword = keyword.strip()
        if not keyword:
            show_toast(self, tr("提示"), tr("请输入搜索关键词"), level="warning")
            return

        import weakref
        from PyQt5.QtWidgets import QProgressDialog
        worker = QuickFindWorker(search_root, keyword, parent=self)
        worker.tab_ref = weakref.ref(current_tab)
        progress = QProgressDialog(tr("正在检索"), tr("取消"), 0, 0, self)
        progress.setWindowTitle(tr("快捷定位"))
        progress.setWindowModality(Qt.NonModal)
        progress.canceled.connect(worker.requestInterruption)
        worker.dialog = progress
        self._quick_find_worker = worker
        worker.completed.connect(self._quick_find_completed)
        worker.finished.connect(self._quick_find_finished)
        progress.show()
        worker.start()
        _retain_thread_until_finished(worker)

    def _quick_find_finished(self):
        worker = self.sender()
        worker.dialog.close()
        worker.dialog.deleteLater()
        if worker is getattr(self, '_quick_find_worker', None):
            self._quick_find_worker = None

    def _quick_find_completed(self, search_root, matched_paths, error):
        from PyQt5 import sip
        worker = self.sender()
        if worker is not getattr(self, '_quick_find_worker', None) or worker.isInterruptionRequested():
            return
        current_tab = worker.tab_ref()
        if (current_tab is None or sip.isdeleted(current_tab) or current_tab is not self.get_active_pane()
                or current_tab.current_path != search_root):
            return
        worker.dialog.hide()
        if error:
            show_toast(self, tr("错误"), tr("快捷检索失败: {}").format(error), level="error")
            return
        if not matched_paths:
            show_toast(self, tr("提示"), tr("未找到匹配项"), level="info")
            return

        selected_path = matched_paths[0]
        if len(matched_paths) > 1:
            picker = QuickFindResultsDialog(matched_paths, self)
            picker.setWindowTitle(tr("选择匹配项（共 {} 项）").format(len(matched_paths)))
            ok = picker.exec_()
            self._guard_shortcuts_after_modal()
            if not ok or not picker.selected_path:
                return
            selected_path = picker.selected_path

        if sip.isdeleted(current_tab) or current_tab.current_path != search_root or current_tab is not self.get_active_pane():
            return
        selected_name = os.path.basename(selected_path)
        current_tab.select_file_in_explorer(selected_name)
        show_toast(self, tr("快捷定位"), tr("已选中: {}").format(selected_name), level="info")
    
    def keyPressEvent(self, event):
        """处理快捷键（备用方案，主要使用QShortcut）"""
        # 保留此方法以防QShortcut在某些情况下不工作
        super().keyPressEvent(event)

    def _guard_shortcuts_after_modal(self, cooldown_ms=250):
        """模态输入框关闭后，短暂屏蔽轮询快捷键，避免把输入过程误判为组合键。"""
        self._last_keys_state.clear()
        # 立即消耗所有非修饰键的 GetAsyncKeyState 粘性位（bit0）。
        # 场景：用户在弹窗内输入了包含快捷键字符的关键词（如 "em_rtc" 含 't'），
        # 弹窗关闭后该粘性位残留，下次用户恰好按住 Ctrl 时会产生幽灵 Ctrl+T 触发。
        try:
            _drain = ctypes.windll.user32.GetAsyncKeyState
            for _vk in (0x5A, 0x58, 0x43, 0x56, 0x2E, 0x4C, 0x54, 0x41, 0x57, 0x46, 0x47,
                    0x44, 0x51, 0x09, 0x25, 0x27, 0x26, 0x28, 0x74):
                _drain(_vk)
        except Exception:
            pass
        self._shortcut_modal_guard_until = time.monotonic() + max(0, cooldown_ms) / 1000.0
        self._shortcut_wait_for_modifier_release = True
    
    def eventFilter(self, obj, event):
        """应用级别的事件过滤器（暂时不使用，因为被QAxWidget拦截）"""
        # 由于QAxWidget在底层拦截事件，eventFilter接收不到事件
        # 现在使用定时器轮询方式处理快捷键
        return super().eventFilter(obj, event)
    
    def _start_shortcut_listener(self):
        hook = _ShortcutKeyHook(self)
        hook.keyPressed.connect(self._on_shortcut_key)
        if hook.start():
            self._shortcut_key_hook = hook
            debug_print("[ShortcutHook] WH_KEYBOARD_LL installed, polling disabled")
            return
        hook.deleteLater()
        debug_print("[ShortcutHook] Keyboard hook unavailable, falling back to polling")
        self._shortcut_timer.start(SHORTCUT_POLL_ACTIVE_MS)

    def _stop_shortcut_listener(self):
        hook, self._shortcut_key_hook = getattr(self, '_shortcut_key_hook', None), None
        if hook is not None:
            hook.stop()

    def _shortcut_gate(self, wait_for_release):
        """返回 (是否屏蔽快捷键, 本进程是否在前台)。"""
        from PyQt5.QtWidgets import QApplication, QLineEdit, QTextEdit, QPlainTextEdit
        if isinstance(QApplication.focusWidget(), (QLineEdit, QTextEdit, QPlainTextEdit)):
            return True, False
        # 以前台窗口的进程归属判断：嵌入 Shell 视图持有焦点时 activeWindow() 可能为 None
        if _foreground_pid() != os.getpid():
            return True, False
        # 本进程其他 Qt 顶层窗口（如非模态搜索框）持有焦点时不响应
        active_win = QApplication.activeWindow()
        if active_win is not None and active_win is not self:
            return True, False
        if getattr(self, '_shortcut_wait_for_modifier_release', False):
            get_state = ctypes.windll.user32.GetAsyncKeyState
            if wait_for_release and any(get_state(vk) & 0x8000 for vk in (0x11, 0x10, 0x12)):
                return True, True
            self._shortcut_wait_for_modifier_release = False
        if time.monotonic() < getattr(self, '_shortcut_modal_guard_until', 0):
            return True, True
        return False, True

    def _on_shortcut_key(self, vk, ctrl, shift, alt):
        try:
            if is_typing_key(vk, ctrl, alt):
                self._last_typing_key_at = time.monotonic()
            # 钩子只上报新的按下事件，不存在轮询的残留按键问题，无需等待修饰键松开
            blocked, _foreground = self._shortcut_gate(wait_for_release=False)
            if blocked:
                return
            if vk == 0x20 and not (ctrl or shift or alt):
                self._preview_selection()
                return
            self._run_shortcut(vk, ctrl, shift, alt)
        except Exception as e:
            debug_print(f"[ShortcutHook] dispatch error: {e}")

    def _preview_selection(self):
        if time.monotonic() - getattr(self, '_last_typing_key_at', 0) < TYPING_GUARD_SECONDS:
            return
        if not file_view_has_focus():
            return
        tab = self.get_active_pane()
        if tab is None or not hasattr(tab, '_get_selected_paths'):
            return

        def selected(paths):
            if (not file_view_has_focus()
                    or time.monotonic() - getattr(self, '_last_typing_key_at', 0) < TYPING_GUARD_SECONDS):
                return
            path = next((item for item in (paths or []) if item), None)
            if not path:
                return
            optional_components = self.config.get('optional_components', {})
            documents_enabled = (isinstance(optional_components, dict)
                                 and optional_components.get('documents', False))
            ensure_host = getattr(self, '_ensure_preview_host', None)
            host = ensure_host() if ensure_host is not None else None
            if host is not None and host.open(path, self.config.get('language', 'zh'),
                                              self.config.get('theme', 'system'), documents_enabled):
                return
            if host is not None:
                debug_print("[Preview] resident preview unavailable, falling back to one-shot process")
                host.stop()
                QTimer.singleShot(2000, ensure_host)
            from .preview_host import preview_base_command
            command = preview_base_command()
            command.extend([
                '--preview', path, self.config.get('language', 'zh'), self.config.get('theme', 'system'),
                '1' if documents_enabled else '0',
            ])
            try:
                subprocess.Popen(command, close_fds=True)
            except OSError as error:
                debug_print(f"[Preview] launch failed: {error}")
                show_toast(self, tr("错误"), tr("无法启动预览：{}").format(error), level="error")

        _request_live_tab_selection(self, tab, selected)

    def _ensure_preview_host(self):
        """启动（或复用）常驻预览进程；设置中关闭 preview_resident 时返回 None。"""
        if not self.config.get('preview_resident', True):
            return None
        host = getattr(self, '_preview_host', None)
        if host is None:
            from .preview_host import PreviewHost
            host = self._preview_host = PreviewHost()
        return host if host.start() else None

    def _stop_preview_host(self):
        host = getattr(self, '_preview_host', None)
        if host is not None:
            host.stop()

    def _check_shortcuts(self):
        """轮询兜底：仅在键盘钩子安装失败时运行。"""
        try:
            blocked, foreground = self._shortcut_gate(wait_for_release=True)
            interval = SHORTCUT_POLL_ACTIVE_MS if foreground else SHORTCUT_POLL_INACTIVE_MS
            if self._shortcut_timer.interval() != interval:
                self._shortcut_timer.setInterval(interval)
            if blocked:
                self._last_keys_state.clear()
                return
            get_state = ctypes.windll.user32.GetAsyncKeyState
            ctrl, shift, alt = (bool(get_state(vk) & 0x8000) for vk in (0x11, 0x10, 0x12))
            pressed = []
            for vk in getattr(self, '_shortcut_poll_vks', ()):
                down = bool(get_state(vk) & 0x8000)
                if down and not self._last_keys_state.get(vk, False):
                    pressed.append(vk)
                self._last_keys_state[vk] = down
            for vk in pressed:
                if is_typing_key(vk, ctrl, alt):
                    self._last_typing_key_at = time.monotonic()
            for vk in pressed:
                if vk == 0x20 and not (ctrl or shift or alt):
                    self._preview_selection()
                    continue
                if self._run_shortcut(vk, ctrl, shift, alt):
                    return
        except Exception:
            pass

    def _cycle_main_tab(self, step):
        count = self.tab_widget.count()
        if not count:
            return
        bar = self.tab_widget.tabBar()
        index = self.tab_widget.currentIndex()
        for _attempt in range(count):
            index = (index + step) % count
            if tab_is_available(bar, index):
                break
        self.tab_widget.setCurrentIndex(index)

    def _select_tab_by_number(self, number):
        """Ctrl+1..8 切到活动标签组第 N 个可见标签（折叠分组只算组首），Ctrl+9 切到最后一个。"""
        tabs = self.get_active_group_tabwidget()
        bar = tabs.tabBar()
        visible = [index for index in range(tabs.count()) if tab_is_available(bar, index)]
        position = len(visible) - 1 if number == 9 else number - 1
        if 0 <= position < len(visible):
            tabs.setCurrentIndex(visible[position])

    def _run_shortcut(self, vk, ctrl, shift, alt):
        """执行按键组合绑定的命令，返回是否命中已启用的快捷键。"""
        command = _hotkey_table(self.config).get((ctrl, shift, alt, vk))
        # Ctrl+Shift+数字 是 Explorer 的视图切换，保留给系统
        if command is None and ctrl and not shift and not alt and 0x31 <= vk <= 0x39:
            command = 'switch_tab_number'
        # Alt+D 是 Windows Explorer 标准的聚焦地址栏快捷键，作为未占用时的内置别名
        if command is None and alt and not ctrl and not shift and vk == 0x44:
            command = 'focus_address_bar'
        if command is None:
            return False
        enable_key = _HOTKEY_ENABLE_KEYS.get(command, command)
        if enable_key is not None and not self.config.get("hotkeys", {}).get(enable_key, True):
            return False
        handlers = {
            'new_tab': lambda: self.add_new_tab(),
            'duplicate_tab': self.duplicate_current_tab,
            'close_tab': self.close_current_tab,
            'reopen_tab': self.reopen_closed_tab,
            'next_tab': lambda: self._cycle_main_tab(1),
            'prev_tab': lambda: self._cycle_main_tab(-1),
            'focus_address_bar': self.focus_active_address_bar,
            'switch_pane': self.switch_active_pane,
            'swap_split_panes': self.swap_split_panes,
            'create_new_file': self.create_new_file_in_current_dir,
            'create_new_folder': self.create_new_folder_in_current_dir,
            'switch_tab_number': lambda: self._select_tab_by_number(vk - 0x30),
            'search': self.show_search_dialog,
            'command_palette': lambda: self.show_command_palette(),
            'quick_open': lambda: self.show_quick_open(),
            'color_theme': lambda: self.show_color_theme_picker(),
            'quick_find_current_dir': self.quick_find_in_current_directory,
            'frequent_dirs': self.show_frequent_dirs,
            'go_back': self.go_back_current_tab,
            'go_forward': self.go_forward_current_tab,
            'go_up': self.go_up_current_tab,
            'refresh': self.refresh_current_tab,
            'add_bookmark': self.add_current_tab_bookmark,
            'quick_copy': self.quick_copy_selected_items_for_background_paste,
            'quick_paste': self.quick_paste_to_current_directory,
            'quick_delete': self.quick_delete_selected_items,
            'swap_filenames': self.swap_selected_filenames,
            'copy_to_other_pane': self.copy_selection_to_other_pane,
            'move_to_other_pane': self.move_selection_to_other_pane,
            'undo_file_op': self.undo_last_file_operation,
            'folder_size': self.calculate_selected_folder_size,
            'cancel_file_op': self.quick_cancel_background_file_operation,
            'copy_filename': lambda: self.copy_selected_filename(mode="filename"),
            'copy_filepath': lambda: self.copy_selected_filename(mode="path"),
            'split_view': self.toggle_split_view,
            'insert_group_bookmark': self.insert_tab_group_marker,
            'screenshot': self.start_screenshot,
        }
        debug_print(f"[Shortcut] vk=0x{vk:02X} ctrl={ctrl} shift={shift} alt={alt} -> {command}")
        handlers[command]()
        return True

    def _apply_screenshot_hotkey(self):
        """注册全局截图热键并刷新菜单提示；被其他程序占用时仍可在 TabEx 前台使用。"""
        text = _hotkey_text(self.config, 'screenshot')
        if not self.config.get("hotkeys", {}).get("screenshot", True):
            text = ''
        action = getattr(self, 'screenshot_action', None)
        if action is not None:
            action.setText(f"{tr('屏幕截图')} ({text})" if text else tr('屏幕截图'))
        controller = getattr(self, 'screenshot', None)
        if controller is None:
            return
        parsed = _parse_hotkey(text)
        self._screenshot_hotkey_text = text
        if not controller.apply_hotkey(parsed) and parsed is not None and (parsed[0] or parsed[1] or parsed[2]):
            QTimer.singleShot(1500, self._warn_screenshot_hotkey_unavailable)

    def _warn_screenshot_hotkey_unavailable(self):
        show_toast(self, tr("提示"), tr("全局截图快捷键 {} 已被其他程序占用，仅在 TabEx 前台可用").format(
            getattr(self, '_screenshot_hotkey_text', '')), level="warning")

    def start_screenshot(self, delay_ms=0):
        controller = getattr(self, 'screenshot', None)
        if controller is not None:
            controller.start(delay_ms)

    def show_screenshot_history(self):
        controller = getattr(self, 'screenshot', None)
        if controller is not None:
            controller.show_history()

    def _screenshot_notify(self, message, level='info'):
        show_toast(self, tr("提示"), message, level=level, duration=3000)

    def _apply_hotkey_bindings(self):
        """按当前配置更新轮询兜底的键位、Shell 键盘过滤器和界面上的按键提示。"""
        table = _hotkey_table(self.config)
        poll_vks = {vk for _ctrl, _shift, _alt, vk in table}
        poll_vks.update((0x20, *range(0x30, 0x5B), *range(0xBA, 0xC1), *range(0xDB, 0xE0)))
        if self.config.get("hotkeys", {}).get("switch_tab_number", True):
            poll_vks.update(range(0x31, 0x3A))
        self._shortcut_poll_vks = tuple(sorted(poll_vks))
        _ieb_keyboard_filter.set_tabex_hotkeys(_hotkey_reserved_combos(self.config))
        self._apply_screenshot_hotkey()
        for name in _TOOLBAR_HOTKEY_TOOLTIPS:
            button = getattr(self, name, None)
            if button is not None:
                text = _toolbar_hotkey_tooltip(self, name)
                button.setToolTip(text)
                button.setAccessibleName(text)
        self._refresh_context_actions()

    def preview_batch_rename(self):
        tab = self.get_active_pane()
        if tab is None:
            return

        def selected(paths):
            if not paths:
                show_toast(self, tr("提示"), tr("未选择"), level="warning")
                return
            dialog = BatchRenameDialog(paths, self)
            try:
                accepted = dialog.exec_() == QDialog.Accepted
                plan = dialog.plan() if accepted else {}
            except ValueError as error:
                show_toast(self, tr("重命名失败"), str(error), level="error")
                return
            finally:
                dialog.deleteLater()
                self._guard_shortcuts_after_modal()
            if plan:
                self.get_file_task_panel().start_task('rename', list(plan), rename_plan=plan)
                self.show_file_tasks()

        _request_live_tab_selection(self, tab, selected)

    def show_directory_compare(self):
        left = getattr(self.get_current_tab_widget(), 'current_path', '')
        right = ''
        if getattr(self, '_split_active', False):
            right_tab = self.split_content_stack.currentWidget()
            right = getattr(right_tab, 'current_path', '')
        dialog = getattr(self, '_directory_compare_dialog', None)
        if dialog is None:
            dialog = DirectoryCompareDialog(self, left, right)
            self._directory_compare_dialog = dialog
        elif not dialog.running:
            dialog.paths[0].setText(left)
            dialog.paths[1].setText(right)
        dialog.show()
        dialog.raise_()
        dialog.activateWindow()

    # ── 常用目录与分屏同步浏览（由 FileExplorerTab.current_path 变化驱动） ─────────────
    def on_tab_path_changed(self, tab, old_path, new_path):
        import weakref
        ref = weakref.ref(tab)
        # 路径稳定一段时间后才计入常用目录，避免导航过程中的瞬时路径
        QTimer.singleShot(FREQUENT_DIR_SETTLE_MS, lambda: self._record_frequent_visit(ref, new_path))
        self._queue_sync_browse(tab, old_path, new_path)
        self._refresh_context_actions()

    def _get_frequent_dirs(self):
        store = getattr(self, '_frequent_dirs', None)
        if store is None:
            from .frequent import FrequentDirs
            store = self._frequent_dirs = FrequentDirs()
            store.error_handler = self._notify_data_save_error
            if store.last_error:
                detail = (tr("原文件已另存为 {}").format(os.path.basename(store.recovered_backup))
                          if store.recovered_backup else store.last_error)
                show_toast(self, tr("数据文件无法读取"), detail, level="warning")
        return store

    def _record_frequent_visit(self, ref, path):
        from PyQt5 import sip
        tab = ref()
        if tab is None or sip.isdeleted(tab) or getattr(tab, 'current_path', None) != path:
            return
        if self._get_frequent_dirs().record(path):
            timer = getattr(self, '_frequent_save_timer', None)
            if timer is None:
                timer = self._frequent_save_timer = QTimer(self)
                timer.setSingleShot(True)
                timer.timeout.connect(self._save_frequent_dirs)
            timer.start(FREQUENT_DIR_SAVE_DELAY_MS)

    def _save_frequent_dirs(self):
        store = getattr(self, '_frequent_dirs', None)
        if store is not None:
            store.save()

    def show_frequent_dirs(self):
        from .frequent import FrequentDirsDialog
        store = self._get_frequent_dirs()
        dialog = FrequentDirsDialog(store, self)
        accepted = dialog.exec_() == QDialog.Accepted
        dialog.deleteLater()
        self._save_frequent_dirs()
        if not accepted or not dialog.selected_path:
            return
        path = dialog.selected_path
        pane = self.get_active_pane()
        if dialog.open_in_new_tab or pane is None or not hasattr(pane, 'navigate_to'):
            self.add_new_tab(path, target_tabwidget=self.get_active_group_tabwidget())
        else:
            pane.navigate_to(path)

    def toggle_sync_browse(self):
        enabled = not getattr(self, '_sync_browse', False)
        if enabled and not getattr(self, '_split_active', False):
            key = _hotkey_text(self.config, 'split_view')
            show_toast(self, tr("分屏同步浏览"),
                       tr("请先按 {} 打开左右分屏").format(key) if key else tr("请先打开左右分屏"), level="warning")
            enabled = False
        self._set_sync_browse(enabled)
        if enabled:
            show_toast(self, tr("分屏同步浏览"), tr("已开启：一侧进入子目录或返回上级时，另一侧做相同移动"), level="info")

    def _set_sync_browse(self, enabled):
        self._sync_browse = bool(enabled)
        self._sync_pending = None
        timer = getattr(self, '_sync_browse_timer', None)
        if timer is not None:
            timer.stop()
        for _tabs, stack in self._all_groups():
            for index in range(stack.count()):
                stack.widget(index)._sync_follow_target = None
        action = getattr(self, 'sync_browse_action', None)
        if action is not None:
            action.setChecked(self._sync_browse)
        self._refresh_context_actions()
        debug_print(f"[SyncBrowse] enabled={self._sync_browse}")

    def _queue_sync_browse(self, tab, old_path, new_path):
        follow_target = getattr(tab, '_sync_follow_target', None)
        tab._sync_follow_target = None
        if not getattr(self, '_sync_browse', False) or not getattr(self, '_split_active', False):
            return
        if follow_target == self._normalize_path_for_compare(new_path):
            return  # 只消耗这次跟随的目标路径，不屏蔽随后发生的手动导航
        left, right = self.get_current_tab_widget(), self._get_split_pane()
        follower = right if tab is left else left if tab is right else None
        if follower is None or follower is tab:
            return
        pending = getattr(self, '_sync_pending', None)
        if pending is None or pending['leader'] is not tab:
            # 以第一次变化前的两侧路径为基准，连续多次变化合并为一次跟随
            pending = self._sync_pending = {'leader': tab, 'follower': follower, 'leader_base': old_path,
                                            'follower_base': getattr(follower, 'current_path', '')}
        timer = getattr(self, '_sync_browse_timer', None)
        if timer is None:
            timer = self._sync_browse_timer = QTimer(self)
            timer.setSingleShot(True)
            timer.timeout.connect(self._apply_sync_browse)
        timer.start(SYNC_BROWSE_SETTLE_MS)

    def _apply_sync_browse(self):
        from PyQt5 import sip
        from .paths import map_sync_path
        pending, self._sync_pending = getattr(self, '_sync_pending', None), None
        if (pending is None or not getattr(self, '_sync_browse', False)
                or not getattr(self, '_split_active', False)):
            return
        leader, follower = pending['leader'], pending['follower']
        if sip.isdeleted(leader) or sip.isdeleted(follower):
            return
        left, right = self.get_current_tab_widget(), self._get_split_pane()
        if not ((leader is left and follower is right) or (leader is right and follower is left)):
            return
        if getattr(follower, 'current_path', '') != pending['follower_base']:
            return  # 另一侧已被用户移动，不再跟随
        target = map_sync_path(pending['leader_base'], getattr(leader, 'current_path', ''), pending['follower_base'])
        if not target or self._normalize_path_for_compare(target) == self._normalize_path_for_compare(
                pending['follower_base']):
            return
        is_slow = getattr(follower, '_is_slow_path', lambda _path: False)(target)
        if not is_slow and not os.path.isdir(target):
            show_toast(self, tr("分屏同步浏览"), tr("另一侧没有对应目录：{}").format(target), level="warning",
                       duration=2500)
            return
        follower._sync_follow_target = self._normalize_path_for_compare(target)
        debug_print(f"[SyncBrowse] follow: {pending['follower_base']} -> {target}")
        follower.navigate_to(target)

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
        show_toast(self, tr("工作区"), tr("已保存"), level="success")
        return name

    def manage_named_workspaces(self):
        from .workspace import WorkspaceManagerDialog
        dialog = WorkspaceManagerDialog(self, self)
        dialog.exec_()
        dialog.deleteLater()

    def _choose_named_workspace(self):
        workspaces = self.config.get('named_workspaces', {})
        if not workspaces:
            show_toast(self, tr("工作区"), tr("尚未保存工作区"), level="info")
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
            show_toast(self, tr("工作区"), tr("工作区数据无效"), level="warning")
            return
        with self._batch_tab_restore():
            failures = self._append_workspace_groups(state['groups'])
        if 'active_group' in state:
            self._restore_workspace_side(state)
        self.save_pinned_tabs()
        self._schedule_session_snapshot()
        if failures:
            show_toast(self, tr("工作区"), tr("部分目录无法打开") + ': ' + '\n'.join(failures), level="warning")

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
                _remove_tab_and_page(tab_widget, index)
        if getattr(self, '_split_active', False):
            self._teardown_split_group()
        self._active_pane = None
        self.update_navigation_buttons()

    def switch_named_workspace(self, name, *, state=None):
        if state is None:
            state = self.config.get('named_workspaces', {}).get(name)
        if not SessionController.valid_workspace(state):
            show_toast(self, tr("工作区"), tr("工作区数据无效"), level="warning")
            return False
        previous = self._capture_named_workspace()
        self._workspace_undo = previous
        self.undo_workspace_action.setEnabled(bool(previous['groups']))
        if not self._replace_workspace(state):
            return False
        show_toast(self, tr("工作区"), tr("已切换到 {}").format(name), action_text=tr("撤销"),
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
            show_toast(self, tr("工作区"), tr("部分目录无法打开") + ': ' + '\n'.join(failures), level="warning")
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
        show_toast(self, tr("工作区"), tr("已恢复切换前的标签布局"), level="success")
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

    def _populate_workspace_tools_menu(self, menu):
        from PyQt5.QtWidgets import QStyle
        self.command_palette_action = menu.addAction(
            _hotkey_hint(self.config, tr('查找功能'), 'command_palette'), lambda: self.show_command_palette())
        _set_action_icon(self.command_palette_action, 'menu-command-palette', QStyle.SP_FileDialogContentsView)
        self.quick_open_action = menu.addAction(
            _hotkey_hint(self.config, tr('快速打开...'), 'quick_open'), lambda: self.show_quick_open())
        _set_action_icon(self.quick_open_action, 'menu-quick-open', QStyle.SP_DirOpenIcon)
        self.color_theme_action = menu.addAction(
            _hotkey_hint(self.config, tr('颜色主题...'), 'color_theme'), lambda: self.show_color_theme_picker())
        _set_action_icon(self.color_theme_action, 'menu-color-theme', QStyle.SP_DialogResetButton)
        menu.addSection(tr('新建'))
        self.create_new_file_action = menu.addAction(
            _hotkey_hint(self.config, tr('在当前目录新建文件...'), 'create_new_file'),
            lambda: self.create_new_file_in_current_dir())
        _set_action_icon(self.create_new_file_action, 'menu-new-file', QStyle.SP_FileIcon)
        self.create_new_folder_action = menu.addAction(
            _hotkey_hint(self.config, tr('在当前目录新建文件夹...'), 'create_new_folder'),
            lambda: self.create_new_folder_in_current_dir())
        _set_action_icon(self.create_new_folder_action, 'bm-folder', QStyle.SP_FileDialogNewFolder)
        menu.addSection(tr('文件操作'))
        self.file_tasks_action = menu.addAction(tr('文件任务'), self.show_file_tasks)
        _set_action_icon(self.file_tasks_action, 'file-tasks', QStyle.SP_FileDialogListView)
        recovery = menu.addAction(tr('文件操作恢复摘要'), lambda: self.get_file_task_panel().show_recovery_summary())
        _set_action_icon(recovery, 'file-tasks', QStyle.SP_FileDialogListView)
        self.directory_compare_action = menu.addAction(tr('目录差异比较...'), self.show_directory_compare)
        _set_action_icon(self.directory_compare_action, 'menu-dir-compare', QStyle.SP_FileDialogDetailedView)
        batch_rename_action = menu.addAction(tr('批量重命名...'), self.preview_batch_rename)
        _set_action_icon(batch_rename_action, 'menu-batch-rename', QStyle.SP_FileDialogContentsView)
        self.copy_to_other_pane_action = menu.addAction(
            _hotkey_hint(self.config, tr('复制选中项到另一侧'), 'copy_to_other_pane'),
            self.copy_selection_to_other_pane)
        _set_action_icon(self.copy_to_other_pane_action, 'menu-copy-pane', QStyle.SP_ArrowForward)
        self.move_to_other_pane_action = menu.addAction(
            _hotkey_hint(self.config, tr('移动选中项到另一侧'), 'move_to_other_pane'),
            self.move_selection_to_other_pane)
        _set_action_icon(self.move_to_other_pane_action, 'menu-move-pane', QStyle.SP_ArrowRight)
        self.folder_size_action = menu.addAction(
            _hotkey_hint(self.config, tr('计算选中文件夹大小'), 'folder_size'), self.calculate_selected_folder_size)
        _set_action_icon(self.folder_size_action, 'menu-folder-size', QStyle.SP_DriveHDIcon)
        menu.addSection(tr('撤销'))
        self.undo_file_op_action = menu.addAction(
            _hotkey_hint(self.config, tr('撤销上次文件操作'), 'undo_file_op'), lambda: self.undo_last_file_operation())
        _set_action_icon(self.undo_file_op_action, 'edit-undo', QStyle.SP_BrowserReload)
        self.undo_history_menu = menu.addMenu(tr('撤销历史'))
        _set_action_icon(self.undo_history_menu.menuAction(), 'edit-undo', QStyle.SP_BrowserReload)
        self.undo_history_menu.aboutToShow.connect(lambda: self._populate_undo_history_menu(self.undo_history_menu))
        menu.addSection(tr('收集篮'))
        basket_add_action = menu.addAction(tr('添加选中项到收集篮'), lambda: self.add_selection_to_basket())
        _set_action_icon(basket_add_action, 'menu-basket-add', QStyle.SP_FileDialogNewFolder)
        basket_action = menu.addAction(tr('文件收集篮'), lambda: self.show_file_basket())
        _set_action_icon(basket_action, 'menu-basket', QStyle.SP_DirIcon)
        menu.addSection(tr('导航'))
        bookmarks = menu.addAction(tr('显示书签栏'))
        _set_action_icon(bookmarks, 'menu-quick-open', QStyle.SP_DirOpenIcon)
        bookmarks.setCheckable(True)
        bookmarks.setChecked(self.config.get('show_bookmark_bar', True))
        bookmarks.toggled.connect(lambda visible: self.toggle_bookmark_bar(visible))
        self.frequent_dirs_action = menu.addAction(
            _hotkey_hint(self.config, tr('常用目录...'), 'frequent_dirs'), self.show_frequent_dirs)
        _set_action_icon(self.frequent_dirs_action, 'menu-frequent-dirs', QStyle.SP_DialogOpenButton)
        self.sync_browse_action = menu.addAction(tr('分屏同步浏览'), self.toggle_sync_browse)
        self.sync_browse_action.setCheckable(True)
        self.sync_browse_action.setChecked(bool(getattr(self, '_sync_browse', False)))
        _set_action_icon(self.sync_browse_action, 'menu-sync-browse', QStyle.SP_DirLinkIcon)
        self.swap_split_panes_action = menu.addAction(
            _hotkey_hint(self.config, tr('交换左右分屏'), 'swap_split_panes'),
            lambda: self.swap_split_panes())
        _set_action_icon(self.swap_split_panes_action, 'menu-dir-compare', QStyle.SP_BrowserReload)
        workspace_action = menu.addAction(tr('工作区'), self.manage_named_workspaces)
        _set_action_icon(workspace_action, 'menu-workspace', QStyle.SP_TitleBarNormalButton)
        self.undo_workspace_action = menu.addAction(tr('撤销工作区切换'), lambda: self.undo_workspace_switch())
        self.undo_workspace_action.setEnabled(False)
        _set_action_icon(self.undo_workspace_action, 'menu-undo-workspace', QStyle.SP_ArrowBack)
        self.external_tools_menu = menu.addMenu(tr('外部工具'))
        _set_action_icon(self.external_tools_menu.menuAction(), 'menu-external-tools', QStyle.SP_ComputerIcon)
        cfg_ext_action = self.external_tools_menu.addAction(tr("配置外部工具..."), self.configure_external_tools)
        _set_action_icon(cfg_ext_action, 'menu-sliders', QStyle.SP_FileDialogInfoView)
        self.external_tools_menu.aboutToShow.connect(self._rebuild_external_tools_menu)
        terminals = menu.addMenu(tr('终端与启动工具'))
        _set_action_icon(terminals.menuAction(), 'menu-external-tools', QStyle.SP_ComputerIcon)
        pins = terminals.addMenu(tr('钉选到标题栏'))
        for name, label, handler in (
            ('cmd', 'CMD', 'open_cmd_current_tab'),
            ('powershell', 'PowerShell', 'open_powershell_current_tab'),
            ('git-bash', 'Git Bash', 'open_git_bash_current_tab'),
            ('calculator', tr('计算器'), 'open_calculator'),
        ):
            terminals.addAction(label, lambda _checked=False, method=handler: getattr(self, method)())
            pinned = pins.addAction(label)
            pinned.setCheckable(True)
            pinned.toggled.connect(lambda checked, tool=name: self.toggle_title_tool(tool, checked))
            pins.aboutToShow.connect(lambda action=pinned, tool=name: self._sync_title_tool_pin(action, tool))
        menu.addSection(tr('系统'))
        devmgmt_action = menu.addAction(
            tr('打开设备管理器'),
            lambda: self._open_windows_tool('devmgmt.msc', tr('设备管理器')))
        _set_action_icon(devmgmt_action, 'menu-device-manager', QStyle.SP_ComputerIcon)
        sysprops_action = menu.addAction(
            tr('打开高级系统设置'),
            lambda: self._open_windows_tool('SystemPropertiesAdvanced.exe', tr('高级系统设置')))
        _set_action_icon(sysprops_action, 'menu-system-props', QStyle.SP_DesktopIcon)
        menu.addSection(tr('截图'))
        self.screenshot_action = menu.addAction(tr('屏幕截图'), lambda: self.start_screenshot(250))
        _set_action_icon(self.screenshot_action, 'menu-screenshot', QStyle.SP_DialogApplyButton)
        screenshot_hist_action = menu.addAction(tr('截图历史图库'), self.show_screenshot_history)
        _set_action_icon(screenshot_hist_action, 'menu-screenshot-history', QStyle.SP_DirOpenIcon)
        menu.addSection(tr('危险操作'))
        force_delete = menu.addAction(tr('强制删除'), lambda: self.quick_delete_selected_items())
        _set_action_icon(force_delete, 'edit-delete', QStyle.SP_TrashIcon)
        danger = menu.addAction(tr('永久删除选中项...'), self.permanently_delete_selected)
        _set_action_icon(danger, 'menu-permanent-delete', QStyle.SP_MessageBoxWarning, tone='danger')
        menu.addSection(tr('诊断'))
        self.export_diagnostics_action = menu.addAction(tr('导出崩溃诊断包...'), self.export_diagnostics)
        _set_action_icon(self.export_diagnostics_action, 'menu-diagnostics', QStyle.SP_MessageBoxInformation)
        updates_action = menu.addAction(tr('检查更新...'), lambda: self.check_for_updates(manual=True))
        _set_action_icon(updates_action, 'menu-check-updates', QStyle.SP_BrowserReload)
        about_action = menu.addAction(tr('关于 TabEx...'), lambda: self.show_about())
        _set_action_icon(about_action, 'menu-about', QStyle.SP_MessageBoxInformation)

    def runtime_information(self):
        import sys
        import platform
        from .paths import get_app_base_dir
        values = (
            (tr("版本"), APP_VERSION),
            (tr("运行方式"), tr("打包 EXE") if getattr(sys, 'frozen', False) else tr("源码运行")),
            (tr("启动时间"), time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(self._app_started_at))),
            (tr("Python 版本"), platform.python_version()),
            (tr("解释器 / 可执行文件"), sys.executable),
            (tr("程序目录"), get_app_base_dir()),
            (tr("配置目录"), get_app_config_path()),
            (tr("日志目录"), os.path.dirname(_debuglog._DEBUG_LOG_PATH)),
        )
        phases = MainWindow.startup_phase_summary(self)
        if phases:
            values += ((tr("启动耗时"), phases),)
        return '\n'.join(f'{label}: {value}' for label, value in values)

    def _mark_startup_phase(self, name):
        """记录启动阶段距进程启动的毫秒数（同名阶段只记第一次），写入日志与“关于”信息。"""
        phases = self.__dict__.setdefault('_startup_phases', {})
        if name in phases:
            return
        started = getattr(self, '_app_started_at', None) or time.time()
        phases[name] = max(0, int((time.time() - started) * 1000))
        debug_print(f"[Startup] {name} at {phases[name]} ms")

    def startup_phase_summary(self):
        phases = getattr(self, '_startup_phases', None)
        if not isinstance(phases, dict):
            return ''
        return ' · '.join(f'{name} {value} ms' for name, value in phases.items())

    def show_about(self):
        from PyQt5.QtGui import QFont
        from PyQt5.QtWidgets import QDialog, QPlainTextEdit
        dialog = QDialog(self)
        dialog.setWindowTitle(tr("关于 TabEx"))
        dialog.resize(560, 380)
        _theme.bind_style(dialog, _theme.DIALOG_CSS)
        layout = QVBoxLayout(dialog)
        layout.setContentsMargins(18, 16, 18, 16)
        layout.setSpacing(12)

        header = QHBoxLayout()
        header.setSpacing(12)
        icon_lbl = QLabel(dialog)
        icon_pm = self.windowIcon().pixmap(40, 40)
        if not icon_pm.isNull():
            icon_lbl.setPixmap(icon_pm)
        header.addWidget(icon_lbl)
        title_col = QVBoxLayout()
        title_col.setSpacing(2)
        title_lbl = QLabel(f"TabEx  v{APP_VERSION}", dialog)
        title_font = title_lbl.font()
        title_font.setPointSize(13)
        title_font.setWeight(QFont.DemiBold)
        title_lbl.setFont(title_font)
        sub_lbl = QLabel(tr("Windows 多标签资源管理器增强工具"), dialog)
        sub_lbl.setObjectName('tabexMutedLabel')
        title_col.addWidget(title_lbl)
        title_col.addWidget(sub_lbl)
        header.addLayout(title_col, 1)
        layout.addLayout(header)

        info_text = self.runtime_information()
        info_box = QPlainTextEdit(dialog)
        info_box.setReadOnly(True)
        info_box.setPlainText(info_text)
        layout.addWidget(info_box, 1)

        footer = QHBoxLayout()
        footer.setSpacing(8)
        copy_btn = QPushButton(tr("复制运行信息"), dialog)
        copy_btn.clicked.connect(lambda: (
            QApplication.clipboard().setText(info_text),
            show_toast(self, tr("复制成功"), tr("已复制 TabEx 运行信息"), level="info")
        ))
        footer.addWidget(copy_btn)
        footer.addStretch(1)
        ok_btn = QPushButton(tr("确定"), dialog)
        ok_btn.setObjectName('tabexPrimaryBtn')
        ok_btn.setDefault(True)
        ok_btn.setMinimumWidth(84)
        ok_btn.clicked.connect(dialog.accept)
        footer.addWidget(ok_btn)
        layout.addLayout(footer)
        dialog.exec_()
        dialog.deleteLater()

    def _external_tool_context(self):
        from .context_tools import ToolContext
        pane = self.get_active_pane()
        left = self.get_current_tab_widget()
        right = self._get_split_pane() if getattr(self, '_split_active', False) else None
        selected = pane._get_selected_paths() if hasattr(pane, '_get_selected_paths') else []
        return ToolContext(cwd=getattr(pane, 'current_path', ''), selected=tuple(selected),
                           left=getattr(left, 'current_path', ''), right=getattr(right, 'current_path', ''))

    def _rebuild_external_tools_menu(self):
        from .context_tools import configured_tools, populate_tools_menu
        try:
            populate_tools_menu(self.external_tools_menu, configured_tools(self.config),
                                self._external_tool_context(), self)
        except ValueError as error:
            self.external_tools_menu.clear()
            action = self.external_tools_menu.addAction(str(error))
            action.setEnabled(False)
        self.external_tools_menu.addSeparator()
        cfg_ext_action = self.external_tools_menu.addAction(tr("配置外部工具..."), self.configure_external_tools)
        _set_action_icon(cfg_ext_action, 'menu-sliders')

    def configure_external_tools(self):
        from .context_tools import configured_tools, ContextToolsDialog
        try:
            tools = configured_tools(self.config)
        except ValueError as error:
            show_toast(self, tr("外部工具"), str(error), level='error')
            return
        dialog = ContextToolsDialog(tools, self, self._external_tool_context())
        if dialog.exec_():
            self.config['external_tools'] = dialog.tools
            self.save_config(immediate=True)
        dialog.deleteLater()

    def _update_task_indicator(self):
        from PyQt5.QtGui import QCursor
        from PyQt5.QtWidgets import QStyle, QToolTip
        panel = getattr(self, '_file_task_panel', None)
        running, failed = panel.task_counts() if panel is not None else (0, 0)
        summary = tr('文件任务：运行 {}，失败 {}').format(running, failed)
        button = getattr(self, 'file_tasks_button', None)
        if button is not None:
            _set_tool_icon(button, 'task-warning' if failed else 'file-tasks',
                           QStyle.SP_MessageBoxWarning if failed else QStyle.SP_FileDialogDetailedView,
                           max(16, int(16 * getattr(self, 'dpi_scale', 1.0))))
            count = running if running else failed
            # 没有任务时只显示图标，与其它工具栏按钮同宽；有任务时在图标旁显示数量
            button.setText('' if not count else str(count) if count < 100 else '99+')
            button.setToolButtonStyle(Qt.ToolButtonTextBesideIcon if count else Qt.ToolButtonIconOnly)
            scale = getattr(self, 'dpi_scale', 1.0)
            button.setFixedWidth(int((56 if count else 32) * scale))
            succeeded, failed_items = panel.task_item_counts() if panel is not None else (0, 0)
            tooltip = summary + '\n' + tr('成功 {} 项，失败 {} 项').format(succeeded, failed_items)
            previous = button.toolTip()
            refresh_hover = (tooltip != previous and QToolTip.isVisible() and QToolTip.text() == previous
                             and button.isVisible() and button.rect().contains(button.mapFromGlobal(QCursor.pos())))
            button.setToolTip(tooltip)
            button.setAccessibleName(tooltip)
            if refresh_hover:
                QToolTip.showText(QCursor.pos(), tooltip, button, button.rect())
        action = getattr(self, 'file_tasks_action', None)
        if action is not None:
            action.setText(summary if running or failed else tr('文件任务'))

    def get_file_task_panel(self):
        if getattr(self, '_file_task_panel', None) is None:
            self._file_task_panel = FileTaskPanel(self)
            from PyQt5.QtWidgets import QDockWidget
            dock = QDockWidget(tr('任务中心'), self)
            dock.setObjectName('tabexFileTaskDock')
            dock.setAllowedAreas(Qt.BottomDockWidgetArea)
            dock.setFeatures(QDockWidget.DockWidgetClosable)
            self._file_task_panel.setWindowFlags(Qt.Widget)
            dock.setWidget(self._file_task_panel)
            self.addDockWidget(Qt.BottomDockWidgetArea, dock)
            dock.hide()
            self._file_task_dock = dock
            from .json_store import JsonFileStore
            self._file_task_panel.attach_recovery_store(JsonFileStore(get_app_config_path('file_tasks.json'), dict))
            self._file_task_panel.tasks_changed.connect(self._update_task_indicator)
            try:
                limit = int(self.config.get('file_op_speed_limit', 0) or 0)
            except (TypeError, ValueError):
                limit = 0
            if limit:
                self._file_task_panel.set_speed_limit(limit, persist=False)
        return self._file_task_panel

    def _capture_diagnostic_snapshot(self):
        log_error = _debuglog._DEBUG_LOG_ERROR
        if log_error and not getattr(self, '_debug_log_warning_shown', False):
            self._debug_log_warning_shown = True
            show_toast(self, tr("日志写入失败"), log_error, level="warning")
        elif not log_error:
            self._debug_log_warning_shown = False
        if _debuglog._diagnostics is None:
            return
        _debuglog._diagnostics.heartbeat()
        from PyQt5.QtCore import QT_VERSION_STR, PYQT_VERSION_STR
        try:
            panel = getattr(self, '_file_task_panel', None)
            records = panel.records if panel is not None else []
            tasks = []
            for record in records[-50:]:
                worker = record['worker']
                tasks.append({
                    'operation': record['op'], 'done': record['done'],
                    'sources': len(record['paths']), 'failures': len(record['failed']),
                    'bytes_done': worker.bytes_done if worker is not None else None,
                    'bytes_total': worker.bytes_total if worker is not None else None,
                    'cancel_requested': worker._cancel_requested if worker is not None else False,
                })
            retained = []
            for worker in list(_retained_background_threads):
                try:
                    retained.append({'type': type(worker).__name__, 'running': worker.isRunning()})
                except RuntimeError:
                    pass
            groups, hibernated = [], 0
            for _tabs, stack in self._all_groups():
                groups.append(stack.count())
                hibernated += sum(bool(getattr(stack.widget(index), '_hibernated', False))
                                  for index in range(stack.count()))
            rss_mb = get_process_memory_usage_mb()
            resources = get_process_resources() or {}
            _debuglog._diagnostics.snapshot({
                'qt': QT_VERSION_STR, 'pyqt': PYQT_VERSION_STR,
                'tabs_per_group': groups, 'split': bool(getattr(self, '_split_active', False)),
                'python_threads': threading.active_count(), 'rss_mb': rss_mb, **resources,
                'retained_threads': retained[:100], 'tasks': tasks, 'task_count': len(records),
                'search_windows': len(getattr(self, 'search_dialogs', []) or []),
            })
            now = time.monotonic()
            if now - getattr(self, '_last_resource_sample', -RESOURCE_SAMPLE_INTERVAL_S) >= RESOURCE_SAMPLE_INTERVAL_S:
                self._last_resource_sample = now
                _debuglog._diagnostics.sample({
                    'rss_mb': rss_mb, **resources,
                    'python_threads': threading.active_count(),
                    'thread_names': _thread_name_summary(),
                    'tabs': sum(groups), 'hibernated_tabs': hibernated,
                    'running_background_threads': sum(1 for item in retained if item['running']),
                    'running_tasks': sum(1 for record in records if not record['done']),
                    'search_windows': len(getattr(self, 'search_dialogs', []) or []),
                    'toasts': len(_active_toasts),
                })
        except Exception as error:
            _debuglog._diagnostics.record('snapshot_failed', type(error).__name__)

    def export_diagnostics(self):
        from PyQt5.QtWidgets import QFileDialog, QMessageBox
        if _debuglog._diagnostics is None:
            if _debuglog._DEBUG_MODE:
                message = tr("诊断记录不可用，请检查本地目录写入权限。")
            else:
                message = tr("请先在“设置 > 高级 > 调试设置”中启用调试记录，重现问题后再导出诊断包。")
            QMessageBox.warning(self, tr("诊断包"), message)
            return
        if getattr(self, '_diagnostic_export_worker', None) is not None:
            return
        text = tr("诊断包包含最近运行的版本、异常调用栈、任务状态和筛选后的日志。\n"
                  "不收集配置、聊天、书签或文件内容；路径和常见凭据会自动脱敏。\n"
                  "自动脱敏无法保证识别所有敏感信息，请检查 ZIP 内容后再分享。\n"
                  "仅保存到本地，不会自动上传。是否继续？")
        if QMessageBox.question(self, tr("导出崩溃诊断包"), text,
                                QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        destination, _selected = QFileDialog.getSaveFileName(
            self, tr("导出崩溃诊断包"), f'TabEx-diagnostics-{time.strftime("%Y%m%d-%H%M%S")}.zip',
            'ZIP (*.zip)')
        if not destination:
            return
        if not destination.lower().endswith('.zip'):
            destination += '.zip'
            if os.path.exists(destination):
                if QMessageBox.question(self, tr("覆盖文件"), destination,
                                        QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
                    return
        self._capture_diagnostic_snapshot()
        worker = DiagnosticExportWorker(_debuglog._diagnostics, destination, _debuglog._DEBUG_LOG_PATH)
        self._diagnostic_export_worker = worker
        self.export_diagnostics_action.setEnabled(False)
        worker.finished.connect(self._diagnostic_export_finished)
        worker.start()
        _retain_thread_until_finished(worker)

    def _diagnostic_export_finished(self):
        from PyQt5.QtWidgets import QMessageBox
        worker = self._diagnostic_export_worker
        self._diagnostic_export_worker = None
        self.export_diagnostics_action.setEnabled(True)
        if worker.error:
            QMessageBox.warning(self, tr("诊断包导出失败"), worker.error)
        else:
            destination = worker.destination
            show_toast(self, tr("诊断包已保存"), destination, level='success',
                       action_text=tr('打开位置'), action=lambda: self.add_new_tab(os.path.dirname(destination)))

    def toggle_file_tasks(self):
        dock = getattr(self, '_file_task_dock', None)
        if dock is not None and not dock.isHidden():
            dock.hide()
        else:
            self.show_file_tasks()

    def show_file_tasks(self):
        panel = self.get_file_task_panel()
        dock = getattr(self, '_file_task_dock', None)
        if dock is not None:
            dock.show()
            dock.raise_()
        else:
            panel.show()

    def get_file_basket(self):
        from .file_basket import FileBasketDialog
        if getattr(self, '_file_basket', None) is None:
            self._file_basket = FileBasketDialog(self)
        return self._file_basket

    def show_file_basket(self):
        basket = self.get_file_basket()
        basket.show()
        basket.raise_()
        basket.activateWindow()

    def add_paths_to_basket(self, paths):
        basket = self.get_file_basket()
        added = basket.add_paths(paths)
        show_toast(self, tr("文件收集篮"),
                   tr("新增 {} 项，共 {} 项；重复路径不会再次添加").format(added, basket.table.topLevelItemCount()),
                   action_text=tr("打开收集篮"), action=self.show_file_basket)

    def add_selection_to_basket(self):
        pane = self.get_active_pane()
        if pane is None or not hasattr(pane, '_get_selected_paths'):
            show_toast(self, tr("文件收集篮"), tr("请先选择文件或文件夹"), level='warning')
            return

        def selected(paths):
            if not paths:
                show_toast(self, tr("文件收集篮"), tr("请先选择文件或文件夹"), level='warning')
                return
            self.add_paths_to_basket(paths)

        _request_live_tab_selection(self, pane, selected)

    def permanently_delete_selected(self):
        from PyQt5.QtWidgets import QMessageBox
        tab = self.get_active_pane()
        if tab is None:
            return

        def selected(paths):
            if not paths:
                return
            box = QMessageBox(self)
            box.setIcon(QMessageBox.Warning)
            box.setWindowTitle(tr("永久删除"))
            box.setText(tr("选中的文件将永久删除，不进入回收站，无法撤销。是否继续？"))
            box.setDetailedText('\n'.join(paths))
            box.setStandardButtons(QMessageBox.Yes | QMessageBox.No)
            box.button(QMessageBox.Yes).setText(tr("是"))
            box.button(QMessageBox.No).setText(tr("否"))
            # 不可撤销的操作默认选中“否”，避免误按 Enter 直接删除
            box.setDefaultButton(QMessageBox.No)
            box.setEscapeButton(QMessageBox.No)
            details_button = next(button for button in box.buttons()
                                  if box.buttonRole(button) == QMessageBox.ActionRole)
            details_button.setText(tr("显示详情..."))
            details_open = False
            # Qt updates the details button text after emitting clicked.
            details_timer = QTimer(details_button)
            details_timer.setSingleShot(True)
            details_timer.timeout.connect(
                lambda: details_button.setText(tr("隐藏详情...") if details_open else tr("显示详情...")))

            def update_details_text():
                nonlocal details_open
                details_open = not details_open
                details_timer.start(0)

            details_button.clicked.connect(update_details_text)
            confirmed = box.exec_() == QMessageBox.Yes
            box.deleteLater()
            if confirmed:
                tab._run_file_batch_op('permanent_delete', paths)

        _request_live_tab_selection(self, tab, selected)

    def show_settings_menu(self):
        """显示设置对话框"""
        self.settings_dialog = SettingsDialog(self.config, self)
        dlg = self.settings_dialog
        result = dlg.exec_()
        if result:
            if ENABLE_AI_MCP:
                self.apply_mcp_server_config()
            self.apply_theme_config()
            # 获取新配置
            old_monitor = self.config.get("enable_explorer_monitor", True)
            old_interval = self.config.get("explorer_monitor_interval", 2.0)

            new_monitor = dlg.monitor_cb.isChecked()
            new_interval = dlg.interval_spinbox.value()

            # 更新配置
            self.config["enable_explorer_monitor"] = new_monitor
            self.config["debug_mode"] = dlg.debug_mode_cb.isChecked()
            self.config["explorer_monitor_interval"] = new_interval
            self.config["enable_cache_tabs"] = dlg.cache_tabs_cb.isChecked()
            self.config["enable_tortoisegit_buttons"] = dlg.tortoisegit_buttons_cb.isChecked()
            self.config["preferred_terminal_tool"] = normalize_terminal_tool_name(dlg.preferred_terminal_combo.currentData())

            self.config["enable_title_shortcuts"] = dlg.title_shortcuts_cb.isChecked()
            self.config["enable_mouse_gestures"] = dlg.mouse_gestures_cb.isChecked()
            self.config["file_op_max_workers"] = dlg.file_op_workers_spin.value()
            self.config["file_op_speed_limit"] = int(dlg.speed_limit_combo.currentData() or 0)
            panel = getattr(self, '_file_task_panel', None)
            if panel is not None:
                panel.set_speed_limit(self.config["file_op_speed_limit"], persist=False)
            self.config["show_tab_group_markers"] = dlg.show_tab_group_markers_cb.isChecked()
            self.config["multi_row_tabs"] = dlg.multi_row_tabs_cb.isChecked()
            self.config["background_warmup"] = dlg.background_warmup_cb.isChecked()
            self._shell_warmup.apply()

            # 更新全局调试开关
            set_debug_mode(self.config["debug_mode"])
            diagnostic_timer = getattr(self, "_diagnostic_timer", None)
            if diagnostic_timer is not None:
                if self.config["debug_mode"]:
                    diagnostic_timer.start()
                    self._capture_diagnostic_snapshot()
                else:
                    diagnostic_timer.stop()

            # 更新快捷键配置
            if "hotkeys" not in self.config:
                self.config["hotkeys"] = {}
            self.config["hotkeys"]["new_tab"] = dlg.hotkey_new_tab.isChecked()
            self.config["hotkeys"]["close_tab"] = dlg.hotkey_close_tab.isChecked()
            self.settings_dialog = None
            self.config["hotkeys"]["reopen_tab"] = dlg.hotkey_reopen_tab.isChecked()
            self.config["hotkeys"]["switch_tab"] = dlg.hotkey_switch_tab.isChecked()
            self.config["hotkeys"]["switch_tab_number"] = dlg.hotkey_switch_tab_number.isChecked()
            self.config["hotkeys"]["search"] = dlg.hotkey_search.isChecked()
            self.config["hotkeys"]["navigate"] = dlg.hotkey_navigate.isChecked()
            self.config["hotkeys"]["go_up"] = dlg.hotkey_go_up.isChecked()
            self.config["hotkeys"]["refresh"] = dlg.hotkey_refresh.isChecked()
            self.config["hotkeys"]["add_bookmark"] = dlg.hotkey_add_bookmark.isChecked()
            self.config["hotkeys"]["quick_copy"] = dlg.hotkey_quick_copy.isChecked()
            self.config["hotkeys"]["quick_paste"] = dlg.hotkey_quick_paste.isChecked()
            self.config["hotkeys"]["quick_delete"] = dlg.hotkey_quick_delete.isChecked()
            self.config["hotkeys"]["cancel_file_op"] = dlg.hotkey_cancel_file_op.isChecked()
            self.config["hotkeys"]["copy_filename"] = dlg.hotkey_copy_filename.isChecked()
            self.config["hotkeys"]["copy_filepath"] = dlg.hotkey_copy_filepath.isChecked()
            self.config["hotkeys"]["quick_find_current_dir"] = dlg.hotkey_quick_find_current_dir.isChecked()
            self.config["hotkeys"]["frequent_dirs"] = dlg.hotkey_frequent_dirs.isChecked()
            self.config["hotkeys"]["split_view"] = dlg.hotkey_split_view.isChecked()
            self.config["hotkeys"]["insert_group_bookmark"] = dlg.hotkey_insert_group_bookmark.isChecked()
            self.config["hotkeys"]["screenshot"] = dlg.hotkey_screenshot.isChecked()
            for enable_key in {key for key in _HOTKEY_ENABLE_KEYS.values() if key}:
                switch = getattr(dlg, 'hotkey_' + enable_key, None)
                if switch is not None:
                    self.config["hotkeys"][enable_key] = switch.isChecked()
            self._apply_hotkey_bindings()
            
            self.save_config()

            # 同步标题栏按钮可见性
            self.apply_tortoisegit_buttons_config()
            self.apply_title_shortcuts_config()
            self.apply_tab_group_markers_config()
            self.apply_multi_row_tabs_config()
            
            # 重新设置快捷键
            # 清除旧的快捷键
            for shortcut in getattr(self, 'shortcuts', []):
                shortcut.setEnabled(False)
                shortcut.deleteLater()
            self.shortcuts = []
            # 重新创建快捷键
            self.setup_shortcuts()
            
            # 如果监听状态或间隔改变，重启监听
            if old_monitor != new_monitor or (new_monitor and old_interval != new_interval):
                if old_monitor:
                    self.stop_explorer_monitor()
                if new_monitor:
                    self.monitor_interval = new_interval
                    self.start_explorer_monitor()
        
    def show_bookmark_dialog(self):
        dlg = BookmarkDialog(self.bookmark_manager, self)
        dlg.exec_()
        dlg.deleteLater()
    
    def check_for_updates(self, manual=True):
        """后台查询 GitHub 最新发布；只提示，不下载。"""
        if getattr(self, '_update_worker', None) is not None:
            return
        worker = UpdateCheckWorker(manual)
        worker.completed.connect(self._on_update_check_finished)
        self._update_worker = worker
        worker.start()
        _retain_thread_until_finished(worker)
        if manual:
            show_toast(self, tr("检查更新"), tr("正在查询 GitHub 最新版本…"), level="info", duration=2500)

    def restart_for_update(self, staged_dir):
        """启动暂存的新版本完成替换并退出；仍有任务时拒绝。返回是否已开始退出。"""
        from . import updater
        if self._close_blocked():
            return False
        try:
            updater.launch_applier(staged_dir)
        except (OSError, updater.UpdateError) as error:
            show_toast(self, tr("更新失败"), str(error), level="error")
            return False
        self._update_restart_pending = True
        QTimer.singleShot(0, self.close)
        return True

    def _report_previous_update(self):
        """启动后提示上次应用内更新的结果，并清理暂存目录。"""
        from . import updater
        if not getattr(sys, 'frozen', False):
            return
        result = updater.read_last_result()
        threading.Thread(target=updater.cleanup_staging, name='update-cleanup', daemon=True).start()
        if not result:
            return
        if result.get('ok'):
            show_toast(self, tr("更新完成"), tr("已更新到 TabEx v{}").format(result.get('version', APP_VERSION)),
                       level="success")
        else:
            show_toast(self, tr("更新失败"), tr("已保留原版本：{}").format(result.get('error', '')),
                       level="warning")

    def _maybe_auto_check_updates(self):
        if not self.config.get("auto_update_check", False):
            return
        try:
            last_check = float(self.config.get("last_update_check", 0) or 0)
        except (TypeError, ValueError):
            last_check = 0.0
        if time.time() - last_check >= UPDATE_CHECK_INTERVAL_S:
            self.check_for_updates(manual=False)

    def _on_update_check_finished(self, result):
        self._update_worker = None
        manual = bool(result.get('manual'))
        if result.get('error'):
            debug_print(f"[Update] check failed: {result['error']}")
            if manual:
                show_toast(self, tr("检查更新失败"), result['error'], level="warning",
                           action_text=tr("打开发布页"), action=lambda: _open_release_page(UPDATE_RELEASES_PAGE))
            return
        self.config["last_update_check"] = int(time.time())
        version = result.get('version', '')
        url = result.get('url', UPDATE_RELEASES_PAGE)
        remote, local = _version_tuple(version), _version_tuple(APP_VERSION)
        if remote and local and remote > local:
            # 自动检查对同一版本只提醒一次
            if manual or self.config.get("update_notified_version") != version:
                self.config["update_notified_version"] = version
                if manual:
                    show_update_dialog(self, result)
                else:
                    show_toast(self, tr("发现新版本"), tr("TabEx v{} 已发布，当前为 v{}").format(version, APP_VERSION),
                               level="info", duration=15000, action_text=tr("查看更新"),
                               action=lambda: show_update_dialog(self, result))
        elif manual and remote:
            show_toast(self, tr("检查更新"), tr("当前已是最新版本 v{}").format(APP_VERSION), level="success")
        elif manual:
            show_toast(self, tr("检查更新"), tr("最新发布为 {}，无法读取其版本号").format(result.get('tag', '')),
                       level="info", action_text=tr("查看更新"), action=lambda: _open_release_page(url))
        self.save_config()
    
    def show_search_dialog(self):
        """显示搜索对话框（非模态）"""
        current_tab = self.get_active_pane()
        if not current_tab or not hasattr(current_tab, 'current_path'):
            show_toast(self, tr("提示"), tr("请先打开一个文件夹"), level="warning")
            self.setFocus()
            return
        
        search_path = current_tab.current_path
        
        # 不支持搜索特殊路径
        if search_path.startswith('shell:'):
            show_toast(self, tr("提示"), tr("不支持搜索特殊路径（shell:）"), level="warning")
            self.setFocus()
            return
        
        if not os.path.exists(search_path):
            show_toast(self, tr("提示"), tr("路径不存在: {}").format(search_path), level="warning")
            self.setFocus()
            return
        
        # 创建非模态对话框，传入搜索历史
        dlg = SearchDialog(search_path, self, self.search_history)
        # 恢复上次的大小和位置
        dlg_geo = self.config.get("search_dialog_geometry")
        if dlg_geo and isinstance(dlg_geo, dict):
            try:
                dlg.resize(dlg_geo.get("w", 800), dlg_geo.get("h", 500))
                x, y = dlg_geo.get("x"), dlg_geo.get("y")
                if x is not None and y is not None:
                    dlg.move(x, y)
            except Exception:
                pass
        # 关闭时保存大小和位置
        def _save_geo():
            geo = dlg.geometry()
            self.config["search_dialog_geometry"] = {
                "x": geo.x(), "y": geo.y(),
                "w": geo.width(), "h": geo.height()
            }
            self.save_config()
        dlg.finished.connect(lambda _: _save_geo())
        # 保存对话框引用，防止被垃圾回收
        if not hasattr(self, 'search_dialogs'):
            self.search_dialogs = []
        self.search_dialogs.append(dlg)
        
        # 对话框关闭时从列表中移除（注意: finished信号带int参数，需要兼容lambada）
        dlg.finished.connect(lambda result: self.search_dialogs.remove(dlg) if dlg in self.search_dialogs else None)
        
        # 非模态显示，不阻塞主窗口
        dlg.show()
    
    def add_search_history(self, keyword):
        """添加搜索关键词到历史记录（使用配置的最大值）"""
        if not keyword or not keyword.strip():
            return
        
        keyword = keyword.strip()
        
        # 如果已存在，先移除（避免重复）
        if keyword in self.search_history:
            self.search_history.remove(keyword)
        
        # 添加到列表开头（最新的在前面）
        self.search_history.insert(0, keyword)
        
        # 限制最多保留配置的数量（内存优化）
        if len(self.search_history) > self.max_search_history:
            self.search_history = self.search_history[:self.max_search_history]
        
        # 持久化搜索历史到 config.json
        self.config["search_history"] = self.search_history
        self.save_config()

    def tab_context_menu(self, pos, target_tabwidget=None):
        tw, cs, is_right = self._resolve_group(target_tabwidget)
        bar = tw.tabBar() if tw is not None else None
        if bar is not None and hasattr(bar, 'consume_context_menu_suppression'):
            try:
                if bar.consume_context_menu_suppression():
                    return
            except Exception:
                pass
        tab_index = tw.tabBar().tabAt(pos)
        if tab_index < 0:
            return
        from PyQt5.QtWidgets import QStyle
        tab = cs.widget(tab_index) if cs is not None else None
        is_pinned = hasattr(tab, 'is_pinned') and tab.is_pinned
        menu = QMenu(self)
        _theme.apply_menu_style(menu)
        if is_pinned:
            pin_action = menu.addAction(tr("取消固定"), lambda: self.unpin_tab(tab_index, tw))
        else:
            pin_action = menu.addAction(tr("固定标签"), lambda: self.pin_tab(tab_index, tw))
        _set_action_icon(pin_action, 'menu-workspace', QStyle.SP_TitleBarShadeButton)

        add_bm_action = menu.addAction(tr("添加书签"), lambda: self.add_tab_bookmark(tab))
        _set_action_icon(add_bm_action, 'user-bookmarks', QStyle.SP_FileDialogNewFolder)

        if hasattr(tab, 'set_auto_refresh_frozen'):
            if tab.is_auto_refresh_frozen():
                refresh_action = menu.addAction(
                    tr("恢复自动刷新"), lambda: self.toggle_tab_auto_refresh(tab_index, False, tw))
            else:
                refresh_action = menu.addAction(
                    tr("冻结自动刷新"), lambda: self.toggle_tab_auto_refresh(tab_index, True, tw))
            _set_action_icon(refresh_action, 'view-refresh', QStyle.SP_BrowserReload)

        menu.addSeparator()
        copy_path_act = menu.addAction(tr("复制路径"), lambda: self.copy_tab_path(tab))
        _set_action_icon(copy_path_act, 'menu-copy-pane', QStyle.SP_FileIcon)
        copy_name_act = menu.addAction(tr("复制文件夹名"), lambda: self.copy_tab_folder_name(tab))
        _set_action_icon(copy_name_act, 'bm-folder', QStyle.SP_DirIcon)
        tab_path = str(getattr(tab, 'current_path', '') or '')
        if tab_path and not tab_path.startswith(('shell:', '::')) and os.path.isdir(tab_path):
            term_act = menu.addAction(tr("在此处打开终端"), lambda p=tab_path: self.open_terminal_at_path(p))
            _set_action_icon(term_act, 'app-cmd', QStyle.SP_ComputerIcon)
        dup_act = menu.addAction(tr("复制标签"), lambda: self.duplicate_tab(tab, tw))
        _set_action_icon(dup_act, 'menu-new-file', QStyle.SP_FileDialogContentsView)
        move_act = menu.addAction(
            tr("移到左侧") if is_right else tr("移到右侧"),
            lambda: self.move_tab_to_other_group(tab, tw))
        _set_action_icon(move_act, 'menu-move-pane', QStyle.SP_ArrowRight)

        group = self._tab_group_range(tw, tab_index)
        if group is not None:
            collapsed = bool(getattr(tab, 'tab_group_collapsed', False))
            menu.addSeparator()
            rename_grp_act = menu.addAction(tr("命名分组..."), lambda: self.rename_tab_group(tab, tw))
            _set_action_icon(rename_grp_act, 'menu-batch-rename', QStyle.SP_FileDialogDetailedView)
            fold_grp_act = menu.addAction(tr("展开分组") if collapsed else tr("折叠分组"),
                                          lambda: self.set_tab_group_collapsed(tab, tw, not collapsed))
            _set_action_icon(fold_grp_act, 'view-group', QStyle.SP_TitleBarShadeButton)
            ungroup_act = menu.addAction(tr("取消分组"), lambda: self.ungroup_tab_group(tab, tw))
            _set_action_icon(ungroup_act, 'edit-undo', QStyle.SP_ArrowBack)

            close_grp_act = menu.addAction(tr("关闭该分组"), lambda: self.close_tab_group(tab, tw))
            _set_action_icon(close_grp_act, 'menu-permanent-delete', QStyle.SP_DialogCloseButton, tone='danger')

        menu.addSeparator()
        close_others = menu.addAction(tr("关闭其他标签"), lambda: self.close_other_tabs(tab, tw))
        close_right = menu.addAction(tr("关闭右侧标签"), lambda: self.close_tabs_to_right(tab, tw))
        _set_action_icon(close_others, 'window-close', QStyle.SP_DialogCloseButton)
        _set_action_icon(close_right, 'go-next', QStyle.SP_ArrowRight)

        close_others.setEnabled(bool(self._closable_tabs(tw, tab, right_only=False)))
        close_right.setEnabled(bool(self._closable_tabs(tw, tab, right_only=True)))

        exec_menu(menu, tw.tabBar().mapToGlobal(pos))

    def _reveal_hidden_current_tab(self, tab_widget, index):
        """选中了折叠分组中被隐藏的标签时展开该分组。"""
        bar = tab_widget.tabBar() if tab_widget is not None else None
        if bar is not None and 0 <= index < bar.count() and not tab_is_available(bar, index):
            self._apply_tab_grouping_for_pane(tab_widget)

    def copy_tab_path(self, tab):
        path = str(getattr(tab, 'current_path', '') or '')
        if not path:
            return
        if not path.startswith(('shell:', '::')):
            separator = self.config.get("breadcrumb_copy_separator", "/")
            path = path.replace("\\", "/").replace("/", separator)
        QApplication.clipboard().setText(path)
        show_toast(self, tr("复制成功"), tr("路径: {}").format(path), level="info")

    def copy_tab_folder_name(self, tab):
        """复制标签对应的末级文件夹名。"""
        path = str(getattr(tab, 'current_path', '') or '').strip()
        if not path:
            return
        cleaned = path.rstrip('\\/')
        name = os.path.basename(cleaned) or cleaned
        QApplication.clipboard().setText(name)
        show_toast(self, tr("复制成功"), name, level="info")

    def open_terminal_at_path(self, directory):
        """在指定本地目录打开 Windows Terminal（优先）或 PowerShell。"""
        if not directory or not os.path.isdir(directory):
            show_toast(self, tr("提示"), tr("请先打开一个本地文件夹"), level="warning")
            return False
        import shutil
        import subprocess
        wt_exe = shutil.which('wt.exe') or shutil.which('wt')
        try:
            if wt_exe:
                subprocess.Popen([wt_exe, '-d', directory])
            else:
                ps_exe = shutil.which('pwsh.exe') or shutil.which('powershell.exe') or 'cmd.exe'
                subprocess.Popen([ps_exe], cwd=directory)
            return True
        except OSError as error:
            show_toast(self, tr("打开终端失败"), str(error), level="error")
            return False

    def create_new_folder_in_current_dir(self):
        """在当前活动面板目录快速创建新文件夹并在视图中选中。"""
        pane = self.get_active_pane()
        directory = str(getattr(pane, 'current_path', '') or '').strip()
        if not directory or directory.startswith(('shell:', '::')) or not os.path.isdir(directory):
            show_toast(self, tr("提示"), tr("请先打开一个本地文件夹"), level="warning")
            return False
        name, ok = QInputDialog.getText(self, tr("新建文件夹"), tr("请输入文件夹名称："))
        if not ok:
            return False
        folder_name = str(name or '').strip()
        invalid_chars = set('<>:"/\\|?*')
        if not folder_name or folder_name in ('.', '..') or any(ch in invalid_chars or ord(ch) < 32 for ch in folder_name):
            show_toast(self, tr("文件名无效"), tr("文件名包含非法字符或为空"), level="warning")
            return False
        target = os.path.join(directory, folder_name)
        if os.path.exists(target):
            show_toast(self, tr("文件已存在"), tr("已存在同名项目: {}").format(folder_name), level="warning")
            return False
        try:
            os.makedirs(target, exist_ok=False)
        except OSError as error:
            show_toast(self, tr("新建文件夹失败"), str(error), level="error")
            return False
        MainWindow._journal_create(self, target)
        if hasattr(pane, 'refresh_view'):
            try:
                pane.refresh_view()
            except Exception:
                pass
        if hasattr(pane, 'select_file_in_explorer'):
            QTimer.singleShot(180, lambda p=pane, fn=folder_name: p.select_file_in_explorer(fn))
        show_toast(self, tr("已创建文件夹"), folder_name, level="success")
        return True

    def swap_split_panes(self):
        """在左右分屏模式下无损交换左侧与右侧全部标签组（无需重建 COM 视图）。"""
        if not getattr(self, '_split_active', False):
            show_toast(self, tr("分屏对比"), tr("请先开启左右分屏（F3）"), level="info")
            return False
        ltw, lcs = self.tab_widget, self.content_stack
        rtw = getattr(self, 'split_tab_widget', None)
        rcs = getattr(self, 'split_content_stack', None)
        if rtw is None or rcs is None or ltw.count() == 0 or rtw.count() == 0:
            return False
        left_cur = max(0, ltw.currentIndex())
        right_cur = max(0, rtw.currentIndex())
        active_was_right = (self.get_active_pane() is self._get_split_pane())
        left_items = [(ltw.tabText(i), lcs.widget(i)) for i in range(ltw.count())]
        right_items = [(rtw.tabText(i), rcs.widget(i)) for i in range(rtw.count())]

        ltw.blockSignals(True)
        rtw.blockSignals(True)
        try:
            for _title, widget in left_items:
                if widget is not None:
                    lcs.removeWidget(widget)
            for _title, widget in right_items:
                if widget is not None:
                    rcs.removeWidget(widget)
            while ltw.count() > 0:
                _remove_tab_and_page(ltw, ltw.count() - 1)
            while rtw.count() > 0:
                _remove_tab_and_page(rtw, rtw.count() - 1)

            for idx, (title, widget) in enumerate(right_items):
                if widget is not None:
                    lcs.insertWidget(idx, widget)
                    ltw.insertTab(idx, QWidget(), title)
            for idx, (title, widget) in enumerate(left_items):
                if widget is not None:
                    rcs.insertWidget(idx, widget)
                    rtw.insertTab(idx, QWidget(), title)

            if ltw.count():
                new_left_idx = min(right_cur, ltw.count() - 1)
                ltw.setCurrentIndex(new_left_idx)
                lcs.setCurrentIndex(new_left_idx)
            if rtw.count():
                new_right_idx = min(left_cur, rtw.count() - 1)
                rtw.setCurrentIndex(new_right_idx)
                rcs.setCurrentIndex(new_right_idx)
        finally:
            ltw.blockSignals(False)
            rtw.blockSignals(False)

        for tw_obj in (ltw, rtw):
            try:
                self._apply_tab_grouping_for_pane(tw_obj)
            except Exception:
                pass
        for _title, widget in left_items + right_items:
            if widget is not None and hasattr(widget, 'update_tab_title'):
                try:
                    widget.update_tab_title()
                except Exception:
                    pass
        target_tw = rtw if active_was_right else ltw
        self.set_active_pane_to_group(target_tw)
        try:
            self.update_navigation_buttons()
            self._refresh_context_actions()
            self.save_pinned_tabs()
            self._schedule_session_snapshot()
        except Exception:
            pass
        return True

    def duplicate_tab(self, tab, target_tabwidget=None):
        """在原标签右侧打开同一路径的新标签，并加入原标签的分组。"""
        tw, cs, _is_right = self._resolve_group(target_tabwidget)
        path = str(getattr(tab, 'current_path', '') or '')
        index = cs.indexOf(tab) if cs is not None else -1
        if not path or index < 0:
            return -1
        pinned = bool(getattr(tab, 'is_pinned', False))
        new_index = self.add_new_tab(
            path, is_shell=path.startswith('shell:'), target_tabwidget=tw,
            bookmark_group_color='' if pinned else getattr(tab, 'bookmark_group_color', ''),
            tab_group_name='' if pinned else getattr(tab, 'tab_group_name', ''))
        if new_index >= 0 and not pinned and new_index != index + 1:
            tw.tabBar().moveTab(new_index, index + 1)
            new_index = index + 1
        return new_index

    def duplicate_current_tab(self):
        """复制当前活动面板所在的标签页。"""
        tw = self.get_active_group_tabwidget()
        _tw, cs, _is_right = self._resolve_group(tw)
        pane = cs.widget(tw.currentIndex()) if (cs is not None and tw is not None and tw.currentIndex() >= 0) else self.get_active_pane()
        if pane is None:
            return -1
        return self.duplicate_tab(pane, tw)

    def focus_active_address_bar(self):
        """聚焦当前活动面板的地址栏并进入编辑模式。"""
        pane = self.get_active_pane()
        bar = getattr(pane, 'path_bar', None)
        if bar is not None and hasattr(bar, 'enter_edit_mode'):
            bar.enter_edit_mode()
            return True
        return False

    def switch_active_pane(self):
        """在左右分屏模式下切换当前活动面板。"""
        if not getattr(self, '_split_active', False):
            return False
        current = self.get_active_pane()
        target_tw = self.tab_widget if current is self._get_split_pane() else self.split_tab_widget
        self.set_active_pane_to_group(target_tw)
        return True

    def create_new_file_in_current_dir(self):
        """在当前活动面板目录快速创建空白文件并在视图中选中。"""
        pane = self.get_active_pane()
        directory = str(getattr(pane, 'current_path', '') or '').strip()
        if not directory or directory.startswith(('shell:', '::')) or not os.path.isdir(directory):
            show_toast(self, tr("提示"), tr("请先打开一个本地文件夹"), level="warning")
            return False
        name, ok = QInputDialog.getText(self, tr("新建文件"), tr("请输入文件名（例如 notes.md 或 main.py）："))
        if not ok:
            return False
        filename = str(name or '').strip()
        invalid_chars = set('<>:"/\\|?*')
        if not filename or filename in ('.', '..') or any(ch in invalid_chars or ord(ch) < 32 for ch in filename):
            show_toast(self, tr("文件名无效"), tr("文件名包含非法字符或为空"), level="warning")
            return False
        target = os.path.join(directory, filename)
        if os.path.exists(target):
            show_toast(self, tr("文件已存在"), tr("已存在同名项目: {}").format(filename), level="warning")
            return False
        try:
            with open(target, 'x', encoding='utf-8'):
                pass
        except OSError as error:
            show_toast(self, tr("新建文件失败"), str(error), level="error")
            return False
        MainWindow._journal_create(self, target)
        if hasattr(pane, 'refresh_view'):
            try:
                pane.refresh_view()
            except Exception:
                pass
        if hasattr(pane, 'select_file_in_explorer'):
            QTimer.singleShot(180, lambda p=pane, fn=filename: p.select_file_in_explorer(fn))
        show_toast(self, tr("已创建文件"), filename, level="success")
        return True

    def move_tab_to_other_group(self, tab, target_tabwidget=None):
        """左侧标签移到右侧分屏（未分屏时开启分屏），右侧标签移回左侧。"""
        tw, cs, is_right = self._resolve_group(target_tabwidget)
        index = cs.indexOf(tab) if cs is not None else -1
        if index < 0:
            return False
        if not getattr(self, '_split_active', False):
            if is_right:
                return False
            self.tab_widget.setCurrentIndex(index)
            self._enter_split_view()
            return True
        destination = self.tab_widget if is_right else self.split_tab_widget
        return self.move_tab_across_groups(tw, tab, destination, None)

    def _closable_tabs(self, target_tabwidget, keep_tab, right_only):
        """“关闭其他/右侧标签”的目标：同组内除保留标签和固定标签以外的标签。"""
        _tw, cs, _is_right = self._resolve_group(target_tabwidget)
        if cs is None:
            return []
        keep_index = cs.indexOf(keep_tab)
        return [cs.widget(i) for i in range(cs.count())
                if i != keep_index and (not right_only or i > keep_index)
                and cs.widget(i) is not None and not bool(getattr(cs.widget(i), 'is_pinned', False))]

    def _close_tab_widgets(self, target_tabwidget, tabs, keep_tab=None):
        """按对象关闭同组内的多个标签（索引在关闭过程中会变化）；左侧组至少保留一个标签。"""
        tw, cs, is_right = self._resolve_group(target_tabwidget)
        closed = 0
        for tab in list(tabs):
            index = cs.indexOf(tab)
            if index < 0 or (not is_right and tw.count() <= 1):
                continue
            self.close_tab(index, target_tabwidget=tw)
            closed += 1
        if keep_tab is not None and cs.indexOf(keep_tab) >= 0:
            tw.setCurrentIndex(cs.indexOf(keep_tab))
        if closed:
            key = _hotkey_text(self.config, 'reopen_tab')
            hint = tr("已关闭 {} 个标签页").format(closed)
            if key:
                hint += tr("，可按 {} 恢复").format(key)
            show_toast(self, tr("关闭标签"), hint, level="info", duration=2500)
        return closed

    def close_other_tabs(self, tab, target_tabwidget=None):
        return self._close_tab_widgets(target_tabwidget, self._closable_tabs(target_tabwidget, tab, False), tab)

    def close_tabs_to_right(self, tab, target_tabwidget=None):
        return self._close_tab_widgets(target_tabwidget, self._closable_tabs(target_tabwidget, tab, True), tab)

    def _tab_group_range(self, target_tabwidget, index):
        """返回 index 所在分组的 (start, end)，未分组或固定标签返回 None。"""
        _tw, cs, _is_right = self._resolve_group(target_tabwidget)
        if cs is None:
            return None
        panes = [cs.widget(i) for i in range(cs.count())]
        return next(((start, end) for start, end, _color in tab_group_runs(panes) if start <= index <= end), None)

    def _tab_group_members(self, tab, target_tabwidget):
        _tw, cs, _is_right = self._resolve_group(target_tabwidget)
        group = self._tab_group_range(target_tabwidget, cs.indexOf(tab)) if cs is not None else None
        return [] if group is None else [cs.widget(i) for i in range(group[0], group[1] + 1)]

    def _after_tab_group_change(self, target_tabwidget):
        tw, _cs, _is_right = self._resolve_group(target_tabwidget)
        self._apply_tab_grouping_for_pane(tw)
        self._schedule_session_snapshot()

    def rename_tab_group(self, tab, target_tabwidget=None):
        members = self._tab_group_members(tab, target_tabwidget)
        if not members:
            return False
        old_name = str(getattr(members[0], 'tab_group_name', '') or '')
        text, ok = QInputDialog.getText(self, tr("命名分组"), tr("分组名称（留空则不显示名称）："), text=old_name)
        self.setFocus()
        if not ok:
            return False
        for member in members:
            member.tab_group_name = text.strip()
        self._after_tab_group_change(target_tabwidget)
        return True

    def set_tab_group_collapsed(self, tab, target_tabwidget, collapsed):
        tw, cs, _is_right = self._resolve_group(target_tabwidget)
        members = self._tab_group_members(tab, target_tabwidget)
        if not members:
            return False
        if collapsed and tw.currentIndex() in [cs.indexOf(member) for member in members[1:]]:
            tw.setCurrentIndex(cs.indexOf(members[0]))
        for member in members:
            member.tab_group_collapsed = bool(collapsed)
        tw.tabBar().animate_group_change(lambda: self._after_tab_group_change(tw))
        return True

    def toggle_tab_group_collapsed(self, index, target_tabwidget=None):
        _tw, cs, _is_right = self._resolve_group(target_tabwidget)
        tab = cs.widget(index) if cs is not None and 0 <= index < cs.count() else None
        if tab is None:
            return False
        return self.set_tab_group_collapsed(tab, target_tabwidget,
                                            not bool(getattr(tab, 'tab_group_collapsed', False)))

    def ungroup_tab_group(self, tab, target_tabwidget=None):
        tw, _cs, _is_right = self._resolve_group(target_tabwidget)
        members = self._tab_group_members(tab, target_tabwidget)
        if not members:
            return False
        for member in members:
            member.bookmark_group_color = ''
            member.tab_group_name = ''
            member.tab_group_collapsed = False
        self._apply_tab_grouping_for_pane(tw)
        self._move_ungrouped_tabs_before_existing_ungrouped(tw, members)
        self.save_pinned_tabs()
        self._schedule_session_snapshot()
        return True

    def close_tab_group(self, tab, target_tabwidget=None):
        tw, _cs, is_right = self._resolve_group(target_tabwidget)
        members = self._tab_group_members(tab, target_tabwidget)
        if not members:
            return 0
        if not is_right and len(members) >= tw.count():
            # 左侧组不能被关空，否则会关闭整个窗口
            self.add_new_tab(target_tabwidget=tw)
        return self._close_tab_widgets(tw, members)

    def toggle_tab_auto_refresh(self, tab_index, frozen, target_tabwidget=None):
        _tw, cs, _is_right = self._resolve_group(target_tabwidget)
        tab = cs.widget(tab_index) if cs is not None else None
        if not tab or not hasattr(tab, 'set_auto_refresh_frozen'):
            return
        is_frozen = tab.set_auto_refresh_frozen(frozen)
        show_toast(
            self,
            tr("自动刷新"),
            tr("当前标签自动刷新已冻结") if is_frozen else tr("当前标签自动刷新已恢复"),
            level="info",
            duration=1800,
        )

    def add_tab_bookmark(self, tab):
        path = getattr(tab, 'current_path', '') if tab is not None else ''
        if not path:
            return
        from .bookmarks import AddBookmarkDialog
        default_name = os.path.basename(path.rstrip('\\/')) or path
        dialog = AddBookmarkDialog(self.bookmark_manager, default_name,
                                   getattr(self, '_last_bookmark_folder_id', None), self)
        accepted = dialog.exec_() == QDialog.Accepted
        folder_id, name = dialog.folder_id(), dialog.bookmark_name()
        dialog.deleteLater()
        # 对话框关闭后，强制将焦点设回主窗口，防止QAxWidget拦截快捷键
        self.setFocus()
        if not accepted:
            return
        self._last_bookmark_folder_id = folder_id
        url = "file:///" + path.replace("\\", "/")
        if self.bookmark_manager.add_bookmark(folder_id, name, url):
            self.populate_bookmark_bar_menu()
        else:
            show_toast(self, tr("添加失败"), tr("未能添加书签，请检查父文件夹。"), level="warning")

    def pin_tab(self, tab_index, target_tabwidget=None):
        tw, cs, _is_right = self._resolve_group(target_tabwidget)
        tab = cs.widget(tab_index) if cs is not None else None
        if tab is None:
            return
        tab.is_pinned = True
        tab.tab_group_separator_after = False
        tab.tab_group_separator_color = ""
        tab.tab_group_separator_name = ""
        tab.bookmark_group_color = ""
        # 重新排序：所有固定的在最左侧（仅作用于该标签组）
        self.sort_tabs_by_pinned(tw)
        self.save_pinned_tabs()

    def unpin_tab(self, tab_index, target_tabwidget=None):
        tw, cs, _is_right = self._resolve_group(target_tabwidget)
        tab = cs.widget(tab_index) if cs is not None else None
        if tab is None:
            return
        tab.is_pinned = False
        move_to_end = tab if not str(getattr(tab, 'bookmark_group_color', '') or '').strip() else None
        self.sort_tabs_by_pinned(tw, move_to_end=move_to_end)
        self.save_pinned_tabs()

    def sort_tabs_by_pinned(self, target_tabwidget=None, move_to_end=None):
        tw, cs, _is_right = self._resolve_group(target_tabwidget)
        if cs is None:
            return
        pinned = []
        unpinned = []
        current_index = tw.currentIndex()
        current_tab = cs.widget(current_index) if current_index >= 0 else None
        for i in range(tw.count()):
            tab = cs.widget(i)
            if hasattr(tab, 'is_pinned') and tab.is_pinned:
                pinned.append(tab)
            else:
                unpinned.append(tab)
        if move_to_end in unpinned:
            unpinned.remove(move_to_end)
            unpinned.append(move_to_end)
        new_tabs = pinned + unpinned
        tabbar = tw.tabBar()
        was_sorting = getattr(tabbar, '_sorting_pinned_tabs', False)
        tabbar._sorting_pinned_tabs = True
        blocked = [(control, control.blockSignals(True)) for control in (tw, cs)]
        try:
            for index, tab in enumerate(new_tabs):
                previous_index = cs.indexOf(tab)
                if previous_index != index:
                    cs.removeWidget(tab)
                    cs.insertWidget(index, tab)
                    tabbar.moveTab(previous_index, index)
            if current_tab is not None:
                tw.setCurrentIndex(cs.indexOf(current_tab))
                cs.setCurrentWidget(current_tab)
        finally:
            tabbar._sorting_pinned_tabs = was_sorting
            for control, was_blocked in reversed(blocked):
                control.blockSignals(was_blocked)
        self._apply_tab_grouping_for_pane(tw)
        self._refresh_tab_labels()
        if hasattr(self, '_on_group_tab_changed'):
            self._on_group_tab_changed(tw, tw.currentIndex())

    def save_pinned_tabs(self):
        """保存固定标签页到config.json（扫描左右两个标签组）"""
        pinned_paths = []
        for _tw, cs in self._all_groups():
            if cs is None:
                continue
            for i in range(cs.count()):
                tab = cs.widget(i)
                if tab and getattr(tab, 'is_pinned', False) and hasattr(tab, 'current_path'):
                    current_path = getattr(tab, 'current_path', '')
                    if not current_path:
                        continue
                    pinned_paths.append(current_path)

        # 更新config并保存
        self.config["pinned_tabs"] = pinned_paths
        self.save_config()
        self._schedule_session_snapshot()
        
        debug_print(f"[Config] Saved {len(pinned_paths)} pinned tabs to config.json")

    def load_pinned_tabs(self):
        """从config.json加载固定标签页"""
        has_pinned = False
        
        # 从config.json读取
        pinned_entries = self.config.get("pinned_tabs", [])
        
        if pinned_entries:
            debug_print(f"[Config] Loading {len(pinned_entries)} pinned tabs from config.json")
            for entry in pinned_entries:
                if isinstance(entry, dict):
                    path = entry.get('path', '')
                    is_shell = bool(entry.get('is_shell', False)) or str(path).startswith('shell:')
                else:
                    path = entry
                    is_shell = str(path).startswith('shell:')
                if path.startswith('shell:') or _tab_target_available(path):
                    try:
                        index = self.add_new_tab(path, is_shell=is_shell, activate=False)
                        if index < 0:
                            continue
                        self.content_stack.widget(index).is_pinned = True
                        has_pinned = True
                        debug_print(f"[Config] ✓ Loaded pinned tab: {path}")
                    except Exception as e:
                        debug_print(f"[Config] ✗ Failed to load pinned tab {path}: {e}")
                else:
                    debug_print(f"[Config] ⚠ Skipping non-existent path: {path}")
        else:
            debug_print("[Config] No pinned tabs found in config.json")

        return has_pinned

    def __init__(self, parent=None):
        super().__init__(parent)
        self._startup_session_pending = True
        self._app_started_at = time.time()

        self.server_socket = None
        self.server_thread = None
        self.monitor_thread = None
        self.server_running = False
        self.explorer_monitoring = False
        self.known_explorer_windows = set()
        self.last_check_time = 0
        self._quick_clipboard_paths = []
        self._quick_clipboard_mode = 'copy'
        
        # 启用主窗口拖拽支持
        self.setAcceptDrops(True)
        
        # 加载配置
        self.config = self.load_config()
        
        # 初始化全局调试开关
        set_debug_mode(self.config.get("debug_mode", False))
        set_explorer_monitor_debug(self.config.get("explorer_monitor_debug", False))
        # 须在创建任何 Shell 视图之前应用：原生视图只在新建时完整采用深色
        _theme.set_theme(self.config.get("theme", "system"))
        
        # 初始化书签管理器
        self.bookmark_manager = BookmarkManager()
        self.bookmark_manager.error_handler = self._notify_data_save_error
        self._last_bookmark_node_id = None
        self._bookmark_effective_colors = {}
        # 检查并自动添加常用书签
        self.ensure_default_bookmarks()
        
        
        # 搜索历史（持久化到config.json）- 使用常量限制大小
        self.search_history = list(self.config.get("search_history", []))[:MAX_SEARCH_HISTORY]
        self.max_search_history = MAX_SEARCH_HISTORY
        
        # 关闭标签页历史 - 使用常量限制大小
        self.closed_tabs_history = []  # 每项格式: {'path': str, 'title': str, 'is_shell': bool}
        self.max_closed_tabs_history = MAX_CLOSED_TABS_HISTORY

        # 窗口恢复状态标记（用于在标题上显示“窗口恢复中”）
        self.is_restoring = False
        self._restore_title_suffix = tr(" - 窗口恢复中")
        
        # 性能优化：延迟初始化UI（先显示基本界面）
        self.init_ui()
        if ENABLE_AI_MCP:
            QTimer.singleShot(0, self.apply_mcp_server_config)
        
        # 根据配置显示/隐藏 TortoiseGit 按钮
        self.apply_tortoisegit_buttons_config()
        # 根据配置显示/隐藏标题栏快捷方式区域
        self.apply_title_shortcuts_config()
        
        # 设置快捷键（在init_ui之后，确保所有组件已创建）
        self.setup_shortcuts()
        
        # 安装应用级别的事件过滤器，确保快捷键始终有效
        from PyQt5.QtWidgets import QApplication
        from PyQt5.QtCore import QTimer
        QApplication.instance().installEventFilter(self)
        
        # 快捷键：优先键盘钩子（事件驱动）；安装失败时退回定时轮询
        self._last_keys_state = {}
        self._shortcut_key_hook = None
        self._shortcut_timer = QTimer(self)
        self._shortcut_timer.timeout.connect(self._check_shortcuts)
        self.screenshot = ScreenshotController(self._screenshot_notify, self)
        self._apply_hotkey_bindings()
        self._start_shortcut_listener()

        # 运行期间持续保存标签会话，异常退出后仍可恢复最近窗口列表。
        self._session_snapshot_debounce_timer = QTimer(self)
        self._session_snapshot_debounce_timer.setSingleShot(True)
        self._session_snapshot_debounce_timer.timeout.connect(self.save_session_snapshot)
        self._session_snapshot_timer = QTimer(self)
        self._session_snapshot_timer.timeout.connect(self.save_session_snapshot)
        self._session_snapshot_timer.start(SESSION_SNAPSHOT_INTERVAL_MS)
        self._housekeeping_runs = 0
        self._housekeeping_timer = QTimer(self)
        self._housekeeping_timer.timeout.connect(self._run_housekeeping)
        self._housekeeping_timer.start(HOUSEKEEPING_INTERVAL_MS)
        self._tab_hibernate_timer = QTimer(self)
        self._tab_hibernate_timer.timeout.connect(self._hibernate_idle_tabs)
        self._tab_hibernate_timer.start(60 * 1000)
        self._update_check_timer = QTimer(self)
        self._update_check_timer.timeout.connect(self._maybe_auto_check_updates)
        self._update_check_timer.start(60 * 60 * 1000)
        QTimer.singleShot(UPDATE_CHECK_DELAY_MS, self._maybe_auto_check_updates)
        QTimer.singleShot(3000, self._report_previous_update)
        self._shell_warmup = ShellWarmup(self)
        self._shell_warmup.apply()

        # 顶部 CPU/内存占用显示（默认关闭，可在设置中开启）
        self._resource_usage_timer = QTimer(self)
        self._resource_usage_timer.timeout.connect(self._update_resource_usage_display)
        self.apply_resource_usage_config()

        
        # 性能优化：延迟加载非关键功能（100ms后加载）
        QTimer.singleShot(100, self._delayed_initialization)

        # 生成并设置 TE 窗口图标：延迟到事件循环启动后执行，
        # 避免 9 张抗锯齿图标（256→16px）的渲染阻塞首帧显示，加快启动感知速度。
        QTimer.singleShot(0, self._setup_window_icon)

    def _setup_window_icon(self):
        """生成并设置 TE 窗口图标（延迟执行，不阻塞启动首帧）。"""
        try:
            te_icon = _build_te_icon()
            self.setWindowIcon(te_icon)
            # 应用级（任务栏）图标已在 main() 早期、主窗口书签菜单创建之前设置。
            # 不在此处调用 QApplication.setWindowIcon：菜单已存在时该调用会向所有顶层
            # 弹出菜单广播图标变更事件；英文界面书签栏溢出时会在弹出菜单间无限递归
            # 传播（WindowIconChange/ApplicationWindowIconChange），导致栈溢出崩溃。
            if hasattr(self, '_title_icon_label'):
                self._title_icon_label.setPixmap(te_icon.pixmap(18, 18))
            debug_print("[Icon] ✓ TE icon set on window")
        except Exception as e:
            debug_print(f"[Icon] ✗ Failed to set TE icon: {e}")
    
    def load_config(self):
        self._config_store = ConfigStore(get_app_config_path("config.json"))
        config = self._config_store.load()
        self._config_recovered_backup = self._config_store.recovered_backup
        self._config_secret_unreadable = self._config_store.secret_unreadable
        return config
    
    def save_config(self, immediate=False):
        """保存配置文件（带防抖：500ms无操作后写盘，避免高频config更改频繁I/O）"""
        if immediate:
            self._flush_config_to_disk()
        else:
            if not hasattr(self, '_config_save_timer') or self._config_save_timer is None:
                from PyQt5.QtCore import QTimer
                self._config_save_timer = QTimer(self)
                self._config_save_timer.setSingleShot(True)
                self._config_save_timer.timeout.connect(self._flush_config_to_disk)
            self._config_save_timer.start(500)

    def _flush_config_to_disk(self):
        store = getattr(self, "_config_store", None)
        if store is None:
            store = self._config_store = ConfigStore(get_app_config_path("config.json"))
        result = store.save(self.config)
        self._last_config_written = store.last_written
        if not result and isinstance(self, QWidget) and not getattr(self, '_config_save_warning_shown', False):
            self._config_save_warning_shown = True
            show_toast(self, tr("配置保存失败"), tr("旧配置已保留，请检查目录权限或磁盘空间"), level="warning")
        elif result:
            self._config_save_warning_shown = False
        return result

    def _get_pinned_paths_from_config(self):
        return SessionController(self)._get_pinned_paths_from_config()

    def _get_last_active_tab_path(self):
        return SessionController(self)._get_last_active_tab_path()

    def _schedule_session_snapshot(self, delay_ms=SESSION_SNAPSHOT_DEBOUNCE_MS):
        if not hasattr(self, '_session_snapshot_debounce_timer') or self._session_snapshot_debounce_timer is None:
            return
        # 节流：距上次实际写入不足 SESSION_SNAPSHOT_MIN_INTERVAL_MS 时，
        # 把延迟延长到凑满最小间隔，防止 DirPoll/FileWatcher 高频触发写盘。
        import time
        now_ms = int(time.monotonic() * 1000)
        last_save_ms = getattr(self, '_last_snapshot_save_time_ms', 0)
        elapsed = now_ms - last_save_ms
        if elapsed < SESSION_SNAPSHOT_MIN_INTERVAL_MS:
            effective_delay = max(int(delay_ms), SESSION_SNAPSHOT_MIN_INTERVAL_MS - elapsed + int(delay_ms))
        else:
            effective_delay = int(delay_ms)
        self._session_snapshot_debounce_timer.start(max(0, effective_delay))

    def _prune_search_dialog_refs(self):
        dialogs = getattr(self, 'search_dialogs', None)
        if dialogs is None:
            return 0
        alive_dialogs = []
        removed = 0
        for dlg in dialogs:
            try:
                dlg.isVisible()
                alive_dialogs.append(dlg)
            except RuntimeError:
                removed += 1
            except Exception:
                alive_dialogs.append(dlg)
        self.search_dialogs = alive_dialogs
        return removed

    def _prune_toast_refs(self):
        alive_toasts = []
        removed = 0
        for toast in list(_active_toasts):
            try:
                if toast.isVisible():
                    alive_toasts.append(toast)
                else:
                    removed += 1
            except RuntimeError:
                removed += 1
            except Exception:
                alive_toasts.append(toast)
        # 原地修改：该列表由提示模块与主窗口共享
        _active_toasts[:] = alive_toasts[:MAX_ACTIVE_TOASTS]
        return removed

    @staticmethod
    def _cleanup_dead_dummy_threads():
        """清除 threading._active 中死亡 QThread 遗留的 _DummyThread 条目。

        PyQt5 的 QThread 子类在运行 Python run() 方法时，会在 threading._active 中
        登记一个 _DummyThread 占位对象。由于 _active 持有强引用，Python 3.9 的
        _DummyThread.__del__ 无法被 GC 触发，导致计数永久增长。
        用 sys._current_frames() 判断底层 OS 线程是否仍存活，对死亡条目执行手动清除。
        """
        import sys
        try:
            live_idents = set(sys._current_frames().keys())
            cleaned = 0
            with threading._active_limbo_lock:
                dead = [
                    ident for ident, t in list(threading._active.items())
                    if isinstance(t, threading._DummyThread) and ident not in live_idents
                ]
                for ident in dead:
                    del threading._active[ident]
                    cleaned += 1
            return cleaned
        except Exception:
            return 0

    def _run_housekeeping(self):
        self._housekeeping_runs += 1
        removed_dialogs = self._prune_search_dialog_refs()
        removed_toasts = self._prune_toast_refs()
        if not self.isActiveWindow():
            self._last_keys_state.clear()

        gc_collected = None
        dummy_cleaned = 0
        if self._housekeeping_runs % HOUSEKEEPING_GC_EVERY_N == 0:
            try:
                import gc
                gc_collected = gc.collect()
            except Exception as e:
                debug_print(f"[Housekeeping] gc.collect failed: {e}")
            dummy_cleaned = self._cleanup_dead_dummy_threads()

        if removed_dialogs or removed_toasts or gc_collected is not None or dummy_cleaned:
            debug_print(
                f"[Housekeeping] dialogs={removed_dialogs} toasts={removed_toasts}"
                f" gc={gc_collected} dummy_threads_cleaned={dummy_cleaned}"
            )

    def apply_resource_usage_config(self):
        """根据配置开启/关闭顶部 CPU/内存占用显示。"""
        timer = getattr(self, '_resource_usage_timer', None)
        if timer is None:
            return
        enabled = self.config.get("show_resource_usage_in_statusbar", False)
        if enabled:
            if not timer.isActive():
                timer.start(2000)  # 每2秒刷新一次，足够直观又低开销
            self._update_resource_usage_display()
        else:
            if timer.isActive():
                timer.stop()
            self.resource_label.hide()
            self.cpu_usage_label.clear()
            self.memory_usage_label.clear()
            self.memory_usage_label.setToolTip('')

    def _update_resource_usage_display(self):
        """在顶部显示整机 CPU/内存占用，占用过高时变色预警。"""
        if not self.config.get("show_resource_usage_in_statusbar", False):
            return

        background = _theme.color('resource-chip-bg')

        def _color(pct):
            if pct >= RESOURCE_CRIT_PERCENT:
                value = _theme.fg("#d32f2f")
            elif pct >= RESOURCE_WARN_PERCENT:
                value = _theme.fg("#e67700")
            else:
                value = _theme.color('titlebar-fg')
            return _theme.titlebar_text(value, background)

        cpu = get_system_cpu_percent()
        mem = get_system_memory_status()
        cpu_text = f"{cpu:.0f}%" if cpu is not None else "--"
        self.cpu_usage_label.setText(f"<span style='color:{_color(cpu if cpu is not None else 0)}'>CPU {cpu_text}</span>")
        if mem is not None:
            used_mb, total_mb, pct = mem
            self.memory_usage_label.setText(f"<span style='color:{_color(pct)}'>{tr('内存')} {pct}%</span>")
            self.memory_usage_label.setToolTip(
                f"{tr('内存')}: {used_mb/1024:.1f} / {total_mb/1024:.1f} GB ({pct}%)\n{tr('点击查看详细内存占用')}")
            self.memory_usage_label.show()
        else:
            self.memory_usage_label.clear()
            self.memory_usage_label.setToolTip('')
            self.memory_usage_label.hide()
        self.resource_label.show()

    def show_resource_details_popup(self, anchor=None):
        """点击顶部 CPU/内存芯片时弹出详细的系统与进程内存占用卡片。"""
        from PyQt5.QtWidgets import QProgressBar, QTreeWidget, QTreeWidgetItem, QHeaderView

        existing = getattr(self, '_resource_popup', None)
        if existing is not None:
            try:
                was_visible = existing.isVisible()
                existing.close()
                if was_visible:
                    self._resource_popup = None
                    return existing
            except RuntimeError:
                pass
            self._resource_popup = None

        popup = QFrame(self, Qt.Popup | Qt.FramelessWindowHint)
        popup.setObjectName('tabexResourcePopup')
        popup.setAttribute(Qt.WA_DeleteOnClose, True)
        popup.setMinimumWidth(int(410 * getattr(self, 'dpi_scale', 1.0)))
        _theme.bind_style(
            popup,
            _theme.DIALOG_CSS +
            "QFrame#tabexResourcePopup { background: @widget-bg; border: 1px solid @widget-border;"
            " border-radius: 8px; }"
            "QTreeWidget { background: @editor-bg; alternate-background-color: @chrome-bg;"
            " border: 1px solid @chrome-border; border-radius: 6px; color: @fg; outline: 0; }"
            "QHeaderView::section { background: @chrome-bg; color: @fg; padding: 4px 6px;"
            " border: none; border-bottom: 1px solid @chrome-border; font-weight: 600; }"
            "QProgressBar { background: @chrome-bg; border: 1px solid @chrome-border;"
            " border-radius: 4px; height: 10px; text-align: center; }"
            "QProgressBar::chunk { background: @focus-border; border-radius: 3px; }"
        )

        layout = QVBoxLayout(popup)
        layout.setContentsMargins(14, 12, 14, 12)
        layout.setSpacing(8)

        header = QHBoxLayout()
        title_lbl = QLabel(tr("内存与系统资源详情"), popup)
        _theme.bind_style(title_lbl, "QLabel { font-weight: 600; font-size: 10.5pt; color: @widget-fg; }")
        header.addWidget(title_lbl)
        header.addStretch()
        refresh_btn = QPushButton(tr("刷新"), popup)
        refresh_btn.setFocusPolicy(Qt.NoFocus)
        header.addWidget(refresh_btn)
        layout.addLayout(header)

        sys_summary_lbl = QLabel(popup)
        sys_summary_lbl.setWordWrap(True)
        _theme.bind_style(sys_summary_lbl, "QLabel { color: @fg; }")
        layout.addWidget(sys_summary_lbl)

        mem_bar = QProgressBar(popup)
        mem_bar.setRange(0, 100)
        mem_bar.setTextVisible(False)
        layout.addWidget(mem_bar)

        app_summary_lbl = QLabel(popup)
        app_summary_lbl.setWordWrap(True)
        _theme.bind_style(
            app_summary_lbl,
            "QLabel { color: @fg-muted; background: @chrome-bg; border: 1px solid @chrome-border;"
            " border-radius: 6px; padding: 6px 8px; }"
        )
        layout.addWidget(app_summary_lbl)

        top_title = QLabel(tr("内存占用较高进程 (Top 8)"), popup)
        _theme.bind_style(top_title, "QLabel { font-weight: 600; color: @fg; }")
        layout.addWidget(top_title)

        tree = QTreeWidget(popup)
        tree.setHeaderLabels([tr("进程"), tr("数量"), tr("工作集"), tr("私有提交")])
        tree.setRootIsDecorated(False)
        tree.setAlternatingRowColors(True)
        tree.setSelectionMode(QTreeWidget.NoSelection)
        tree.setFocusPolicy(Qt.NoFocus)
        tree.setFixedHeight(int(196 * getattr(self, 'dpi_scale', 1.0)))
        hdr = tree.header()
        hdr.setStretchLastSection(False)
        hdr.setSectionResizeMode(0, QHeaderView.Stretch)
        hdr.setSectionResizeMode(1, QHeaderView.ResizeToContents)
        hdr.setSectionResizeMode(2, QHeaderView.ResizeToContents)
        hdr.setSectionResizeMode(3, QHeaderView.ResizeToContents)
        layout.addWidget(tree)

        footer = QHBoxLayout()
        taskmgr_btn = QPushButton(tr("打开任务管理器"), popup)
        taskmgr_btn.setFocusPolicy(Qt.NoFocus)
        close_btn = QPushButton(tr("关闭"), popup)
        close_btn.setFocusPolicy(Qt.NoFocus)
        footer.addWidget(taskmgr_btn)
        footer.addStretch()
        footer.addWidget(close_btn)
        layout.addLayout(footer)

        def _fmt_mb(mb):
            if mb is None:
                return '--'
            if mb >= 1024.0:
                return f"{mb / 1024.0:.2f} GB"
            return f"{mb:.0f} MB"

        def _populate():
            details = get_system_memory_details()
            cpu = get_system_cpu_percent()
            if details:
                mem_bar.setValue(int(details['percent']))
                cpu_str = f"{cpu:.0f}%" if cpu is not None else "--"
                sys_summary_lbl.setText(
                    tr("物理内存: {} / {} ({}%) · 可用 {} | 提交: {} / {} ({}%) | CPU {}")
                    .format(
                        _fmt_mb(details['used_mb']),
                        _fmt_mb(details['total_mb']),
                        details['percent'],
                        _fmt_mb(details['avail_mb']),
                        _fmt_mb(details['commit_used_mb']),
                        _fmt_mb(details['commit_total_mb']),
                        details['commit_percent'],
                        cpu_str,
                    )
                )
            else:
                mem_bar.setValue(0)
                sys_summary_lbl.setText(tr("无法读取系统内存详情"))

            ws_mb = get_process_memory_usage_mb()
            proc_res = get_process_resources() or {}
            total_tabs = 0
            hibernated_tabs = 0
            for _tw, cs in (self._all_groups() if hasattr(self, '_all_groups') else []):
                if cs is None:
                    continue
                for idx in range(cs.count()):
                    total_tabs += 1
                    w = cs.widget(idx)
                    if getattr(w, '_hibernated', False):
                        hibernated_tabs += 1
            app_summary_lbl.setText(
                tr("TabEx 本进程: 工作集 {} · 私有提交 {} · 标签 {} (休眠 {}) · 句柄 {} · GDI/USER {}/{}")
                .format(
                    _fmt_mb(ws_mb),
                    _fmt_mb(proc_res.get('commit_mb')),
                    total_tabs,
                    hibernated_tabs,
                    proc_res.get('handles', '--'),
                    proc_res.get('gdi_objects', '--'),
                    proc_res.get('user_objects', '--'),
                )
            )

            tree.clear()
            rows = get_top_memory_processes(limit=8)
            if not rows:
                item = QTreeWidgetItem([tr("暂无可读取的进程信息"), '', '', ''])
                tree.addTopLevelItem(item)
            else:
                for row in rows:
                    item = QTreeWidgetItem([
                        row['name'],
                        str(row['count']),
                        _fmt_mb(row['working_set_mb']),
                        _fmt_mb(row['private_mb']),
                    ])
                    item.setTextAlignment(1, Qt.AlignRight | Qt.AlignVCenter)
                    item.setTextAlignment(2, Qt.AlignRight | Qt.AlignVCenter)
                    item.setTextAlignment(3, Qt.AlignRight | Qt.AlignVCenter)
                    tree.addTopLevelItem(item)

        def _open_taskmgr():
            popup.close()
            try:
                launch_detached(['taskmgr.exe'])
            except Exception as err:
                show_toast(self, tr("打开任务管理器失败"), str(err), level="warning")

        refresh_btn.clicked.connect(_populate)
        taskmgr_btn.clicked.connect(_open_taskmgr)
        close_btn.clicked.connect(popup.close)
        popup.destroyed.connect(lambda: setattr(self, '_resource_popup', None)
                                if getattr(self, '_resource_popup', None) is popup else None)

        _populate()
        popup.adjustSize()

        target = anchor if anchor is not None else getattr(self, 'memory_usage_label', None)
        if target is not None and target.isVisible():
            pos = target.mapToGlobal(target.rect().bottomLeft())
            pos.setY(pos.y() + 4)
        else:
            pos = self.mapToGlobal(self.rect().topLeft())
        screen = QApplication.screenAt(pos) or QApplication.primaryScreen()
        if screen is not None:
            avail = screen.availableGeometry()
            x = max(avail.left() + 4, min(pos.x(), avail.right() - popup.width() - 4))
            y = max(avail.top() + 4, min(pos.y(), avail.bottom() - popup.height() - 4))
            pos = type(pos)(x, y)
        popup.move(pos)
        self._resource_popup = popup
        popup.show()
        return popup

    def _update_git_status_display(self):
        """只显示当前活动面板、当前路径对应的 Git 缓存。"""
        label = getattr(self, 'git_status_label', None)
        if label is None:
            return
        pane = self.get_active_pane() if hasattr(self, 'content_stack') else None
        path = getattr(pane, 'current_path', '') if pane else ''
        cache = getattr(pane, '_git_status_cache', None) if pane else None
        summary = cache.get('result') if cache and cache.get('path') == path else None
        label.setText(summary or '')
        if summary:
            from PyQt5.QtGui import QTextDocument
            document = QTextDocument()
            document.setHtml(summary)
            label.setToolTip(document.toPlainText())
            label.show()
        else:
            label.setToolTip('')
            label.hide()

    def _restore_last_active_tab(self):
        return SessionController(self)._restore_last_active_tab()

    def _restore_split_session(self):
        return SessionController(self)._restore_split_session()

    def save_session_snapshot(self, immediate=False):
        return SessionController(self).save_session_snapshot(immediate)

    def _warn_recovered_data_files(self):
        """提示启动时无法解析、已改名保留的配置/书签文件。"""
        backups = (getattr(self, '_config_recovered_backup', ''),
                   getattr(getattr(self, 'bookmark_manager', None), 'recovered_backup', ''))
        for backup in filter(None, backups):
            name = os.path.basename(backup)
            show_toast(self, tr("数据文件无法读取"),
                       tr("{} 无法解析，原文件已另存为 {}，本次使用默认内容").format(name.split('.broken-')[0], name),
                       level="warning")
        for store in (getattr(self, '_config_store', None), getattr(self, 'bookmark_manager', None)):
            if store is not None and getattr(store, 'write_blocked', False):
                show_toast(self, tr("数据文件无法读取"),
                           tr("已禁止覆盖 {}，请修复文件或权限后重新启动。").format(os.path.basename(store.path)),
                           level="warning")
        if ENABLE_AI_MCP and getattr(self, '_config_secret_unreadable', False):
            show_toast(self, tr("AI 密钥无法解密"),
                       tr("配置可能来自其他电脑或 Windows 用户，请在 设置 → AI 助手 中重新填写"),
                       level="warning")

    def _notify_data_save_error(self, path, error):
        show_toast(self, tr("数据保存失败"), f"{os.path.basename(path)}: {error}", level="warning")

    def _repair_startup_shortcut(self):
        import sys
        if not getattr(sys, 'frozen', False):
            return
        from .system import repair_stale_startup_shortcut
        if repair_stale_startup_shortcut(sys.executable):
            show_toast(self, tr("开机启动"), tr("程序位置已变化，开机启动已改为当前位置"), level="info")

    def ensure_default_bookmarks(self):
        bm = self.bookmark_manager
        tree = bm.get_tree()
        # 只在bookmark_bar存在且children为空时添加
        if 'bookmark_bar' not in tree:
            # 兼容空书签文件，自动创建bookmark_bar
            import time
            bar_id = str(int(time.time() * 1000000))
            tree['bookmark_bar'] = {
                "date_added": bar_id,
                "id": bar_id,
                "name": tr("书签栏"),
                "type": "folder",
                "children": []
            }
        bar = tree['bookmark_bar']
        # 去重：同一 shell 特殊文件夹的中英文重复书签，按当前语言只保留一种
        if self._dedup_shell_bookmarks(bar):
            bm.save_bookmarks()
        if 'children' not in bar or not bar['children']:
            # 添加常用项目
            import time
            now = int(time.time() * 1000000)
            def make_bm(name, url, icon):
                nonlocal now
                now += 1
                return {
                    "date_added": str(now),
                    "id": str(now),
                    "name": f"{icon} {name}",
                    "type": "url",
                    "url": url
                }
            bar['children'] = [
                make_bm(tr("此电脑"), "shell:MyComputerFolder", "🖥️"),
                make_bm(tr("桌面"), "shell:Desktop", "🗔"),
                make_bm(tr("回收站"), "shell:RecycleBinFolder", "🗑️"),
            ]
            bm.save_bookmarks()

    def _dedup_shell_bookmarks(self, bar):
        """去除书签栏中指向同一 shell 特殊文件夹的中英文重复项。

        对已知的 shell 特殊文件夹（此电脑/回收站/桌面），若存在多条指向同一
        URL 的书签，则按当前语言设置只保留一种命名（语言匹配优先，否则保留首项）。
        返回 True 表示发生了修改。
        """
        children = bar.get('children')
        if not isinstance(children, list):
            return False
        # shell 特殊文件夹 URL（小写）-> 中文基础名（英文名由 tr() 推导）
        special = {
            'shell:mycomputerfolder': '此电脑',
            'shell:recyclebinfolder': '回收站',
            'shell:desktop': '桌面',
        }
        prefer_en = (_i18n._app_language == 'en')

        def _matches_lang(node, zh):
            name = str(node.get('name', ''))
            en = tr(zh)
            if prefer_en and en != zh:
                return en in name
            return zh in name

        # 第一遍：为每个重复 URL 选出要保留的书签
        keepers = {}        # key -> node
        keeper_matched = {}  # key -> bool（保留项是否语言匹配）
        for node in children:
            if not (isinstance(node, dict) and node.get('type') == 'url'):
                continue
            key = str(node.get('url', '')).lower()
            zh = special.get(key)
            if zh is None:
                continue
            matched = _matches_lang(node, zh)
            if key not in keepers:
                keepers[key] = node
                keeper_matched[key] = matched
            elif matched and not keeper_matched[key]:
                keepers[key] = node
                keeper_matched[key] = True

        # 第二遍：重建列表，每个特殊 URL 只保留选中的那一条
        new_children = []
        emitted = set()
        changed = False
        for node in children:
            if isinstance(node, dict) and node.get('type') == 'url':
                key = str(node.get('url', '')).lower()
                if key in special:
                    if key in emitted:
                        changed = True
                        continue
                    emitted.add(key)
                    if keepers[key] is not node:
                        changed = True
                    new_children.append(keepers[key])
                    continue
            new_children.append(node)
        if changed:
            bar['children'] = new_children
        return changed



    def init_ui(self):
        # 获取DPI缩放因子
        from PyQt5.QtWidgets import QApplication
        _i18n.install_qt_translator()
        screen = QApplication.primaryScreen()
        dpi = screen.logicalDotsPerInch()
        self.dpi_scale = dpi / 96.0
        debug_print(f"[MainWindow] DPI scale factor: {self.dpi_scale:.2f}")
        
        # 设置窗口最小尺寸，允许窗口缩小到很小
        min_width = int(400 * self.dpi_scale)
        min_height = int(300 * self.dpi_scale)
        self.setMinimumSize(min_width, min_height)
        
        
        # 保留系统窗口框架，避免无边框窗口最小化恢复后 backing store 停摆。
        self.setWindowFlags(Qt.Window)
        self._use_native_titlebar = native_titlebar_supported()
        if self._use_native_titlebar:
            self.setAttribute(Qt.WA_TranslucentBackground)

        # 填充窗口背景，避免边框与内容之间出现半透明缝隙
        self.setAutoFillBackground(not self._use_native_titlebar)
        # 再次用样式表确保非客户区以主题底色填充；菜单、提示、滚动条统一为 VS Code 风格
        background = 'transparent' if self._use_native_titlebar else '@editor-bg'
        _theme.bind_style(self, "QMainWindow { background: " + background + "; }" + _theme.GLOBAL_CSS)
        
        
        # 创建主容器，无边距，主题底色填充
        main_container = QWidget()
        main_container.setObjectName('tabexMainContainer')
        main_container.setAutoFillBackground(not self._use_native_titlebar)
        _theme.bind_style(main_container, "QWidget { background: @editor-bg; margin: 0px; padding: 0px; border: none; }"
                          + _theme.GLOBAL_CSS + ("QWidget#tabexMainContainer { background: transparent; }"
                                                 if self._use_native_titlebar else ""))
        container_layout = QVBoxLayout(main_container)
        container_layout.setContentsMargins(0, 0, 0, 0)
        container_layout.setSpacing(0)
        
        # 保存主容器引用，用于应用阴影效果
        self._main_container = main_container
        self._apply_window_palettes()
        
        # 创建内容布局
        main_layout = QVBoxLayout()
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)
        
        # 创建自定义标题栏
        self.create_custom_titlebar(main_layout)

        # 创建标签页控件（支持拖放）
        self.tab_widget = DragDropTabWidget(self)
        self.tab_widget.setTabsClosable(False)  # 禁用默认关闭按钮，使用自定义悬停关闭按钮
        self.tab_widget.currentChanged.connect(self.on_tab_changed)

        # 使用自定义 TabBar 支持双击空白区域打开新标签页
        custom_tabbar = CustomTabBar()
        custom_tabbar.main_window = self
        custom_tabbar.owner_tabwidget = self.tab_widget
        self.tab_widget.setTabBar(custom_tabbar)
        custom_tabbar.setExpanding(False)

        # 设置选中标签页背景色为淡黄色
        tabbar = self.tab_widget.tabBar()
        tabbar.setAcceptDrops(True)
        
        # Chrome 两层材质标签：
        # 通道正交 —— 「当前选中」以 @toolbar-surface-bg 实体纸页 + 底部微弧倒角无缝融入正下方地址栏（零边框噪音）；
        # 「标签分组」由 CustomTabBar 用底部贯通彩色细轨 + 组首胶囊表达，绝不与选中态冲突。
        tab_bar_height = int(34 * getattr(self, 'dpi_scale', 1.0))
        self._single_tab_bar_height = tab_bar_height
        tab_margin_top = int(4 * self.dpi_scale)
        tab_padding_h = int(10 * self.dpi_scale)
        tab_radius = int(8 * self.dpi_scale)
        tab_height = tab_bar_height - tab_margin_top

        tab_css = f"""
            QTabBar::tab {{
                background: transparent;
                color: @tab-inactive-fg;
                border: none;
                border-top-left-radius: {tab_radius}px;
                border-top-right-radius: {tab_radius}px;
                margin: {tab_margin_top}px 2px 0px 2px;
                padding: 0px {tab_padding_h}px;
                height: {tab_height}px;
                text-align: left;
            }}
            QTabBar::tab:first {{
                margin-left: {int(8 * self.dpi_scale)}px;
            }}
            QTabBar::tab:hover:!selected {{
                background: @toolbar-hover-bg;
                color: @fg;
                border-top-left-radius: {tab_radius}px;
                border-top-right-radius: {tab_radius}px;
            }}
            QTabBar::tab:selected {{
                background: @toolbar-surface-bg;
                color: @tab-selected-fg;
                font-weight: 600;
                height: {tab_height}px;
                border: none;
                border-top-left-radius: {tab_radius}px;
                border-top-right-radius: {tab_radius}px;
                border-bottom-left-radius: 0px;
                border-bottom-right-radius: 0px;
            }}
            QTabBar[activePane="false"]::tab:selected {{
                background: @tab-active-bg;
                color: @tab-unfocused-active-fg;
                font-weight: normal;
                height: {tab_height}px;
                border: none;
            }}
        """
        _theme.bind_style(tabbar, tab_css)
        tabbar.setProperty('chromeSeamlessTabs', True)
        tabbar.setDrawBase(False)
        tabbar.setElideMode(Qt.ElideLeft)

        # 左侧标签栏容器（位于左侧工作台顶部，活动标签直连下方地址栏）
        tab_bar_container = QWidget()
        self._tab_bar_container = tab_bar_container
        tab_bar_container.setFixedHeight(tab_bar_height)
        _theme.bind_style(tab_bar_container, "background-color: @tab-bar-bg;")
        tab_bar_layout = QHBoxLayout(tab_bar_container)
        tab_bar_layout.setContentsMargins(0, 0, 0, 0)
        tab_bar_layout.setSpacing(0)
        self.tab_widget.setMaximumHeight(tab_bar_height)
        _theme.bind_style(self.tab_widget, "QTabWidget::pane { border: none; }")
        tab_bar_layout.addWidget(self.tab_widget)

        # 右侧分屏标签组（默认隐藏，F3 时随右侧独立工作台一起显示，标签↔地址无缝直连）
        self.split_tab_widget = DragDropTabWidget(self)
        self.split_tab_widget.setTabsClosable(False)
        self.split_tab_widget.currentChanged.connect(self._on_split_tab_changed)
        split_tabbar = CustomTabBar()
        split_tabbar.main_window = self
        split_tabbar.owner_tabwidget = self.split_tab_widget
        self.split_tab_widget.setTabBar(split_tabbar)
        split_tabbar.setExpanding(False)
        split_tabbar.setAcceptDrops(True)
        _theme.bind_style(split_tabbar, tab_css)
        split_tabbar.setProperty('chromeSeamlessTabs', True)
        split_tabbar.setDrawBase(False)
        split_tabbar.setElideMode(Qt.ElideLeft)
        split_tabbar.setContextMenuPolicy(Qt.CustomContextMenu)
        split_tabbar.customContextMenuRequested.connect(
            lambda pos: self.tab_context_menu(pos, self.split_tab_widget))
        self.split_tab_widget.setMaximumHeight(tab_bar_height)
        _theme.bind_style(self.split_tab_widget, "QTabWidget::pane { border: none; }")
        self.split_tab_widget.setVisible(False)
        self._split_active = False

        right_tab_bar_container = QWidget()
        self._right_tab_bar_container = right_tab_bar_container
        right_tab_bar_container.setFixedHeight(tab_bar_height)
        _theme.bind_style(right_tab_bar_container, "background-color: @tab-bar-bg;")
        right_tab_bar_layout = QHBoxLayout(right_tab_bar_container)
        right_tab_bar_layout.setContentsMargins(0, 0, 0, 0)
        right_tab_bar_layout.setSpacing(0)
        right_tab_bar_layout.addWidget(self.split_tab_widget)

        custom_tabbar.rowsHeightChanged.connect(self._update_tab_bar_height)
        split_tabbar.rowsHeightChanged.connect(self._update_tab_bar_height)
        self.apply_multi_row_tabs_config()

        # 右键标签页支持固定/取消固定
        tabbar.setContextMenuPolicy(Qt.CustomContextMenu)
        tabbar.customContextMenuRequested.connect(
            lambda pos: self.tab_context_menu(pos, self.tab_widget))

        # 书签栏（Chrome 抬升工具面底边，只在最底端留一条 1px 分隔线隔开文件列表）
        self.menu_bar = CustomMenuBar(self)
        menu_bar_height = int(32 * getattr(self, 'dpi_scale', 1.0))
        self.menu_bar.setFixedHeight(menu_bar_height)
        self.menu_bar.setSizePolicy(QSizePolicy.Minimum, QSizePolicy.Fixed)
        _theme.bind_style(self.menu_bar, """
            QMenuBar {
                background-color: @toolbar-surface-bg;
                border: none;
                border-bottom: 1px solid @chrome-border;
                padding: 2px 8px;
                spacing: 2px;
            }
            QMenuBar::item {
                padding: 4px 10px;
                margin: 0px 1px;
                background: transparent;
                border-radius: 6px;
                min-width: 0px;
                color: @fg;
            }
            QMenuBar::item:selected {
                background: @toolbar-hover-bg;
            }
            QMenuBar::item:pressed {
                background: @toolbar-active-bg;
            }
        """ + _theme.GLOBAL_CSS)
        self.populate_bookmark_bar_menu()

        self.split_controls = QWidget(self)
        self.split_controls.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)
        split_controls_layout = QHBoxLayout(self.split_controls)
        split_controls_layout.setContentsMargins(6, 2, 6, 2)
        self.sync_browse_button = QToolButton(self.split_controls)
        self.sync_browse_button.setDefaultAction(self.sync_browse_action)
        self.sync_browse_button.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.compare_directories_button = QToolButton(self.split_controls)
        self.compare_directories_button.setDefaultAction(self.directory_compare_action)
        self.compare_directories_button.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.swap_split_button = QToolButton(self.split_controls)
        self.swap_split_button.setDefaultAction(self.swap_split_panes_action)
        self.swap_split_button.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.split_scope_label = QLabel(self.split_controls)
        self.split_scope_label.setMinimumWidth(0)
        self.split_scope_label.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        split_controls_layout.addWidget(self.sync_browse_button)
        split_controls_layout.addWidget(self.compare_directories_button)
        split_controls_layout.addWidget(self.swap_split_button)
        split_controls_layout.addWidget(self.split_scope_label, 1)
        self.split_copy_button = QToolButton(self.split_controls)
        self.split_copy_button.clicked.connect(self.copy_selection_to_other_pane)
        self.split_move_button = QToolButton(self.split_controls)
        self.split_move_button.clicked.connect(self.move_selection_to_other_pane)
        split_controls_layout.addWidget(self.split_copy_button)
        split_controls_layout.addWidget(self.split_move_button)
        self.split_controls.setObjectName('tabexSplitControls')
        _theme.bind_style(self.split_controls,
                          'QWidget#tabexSplitControls { background: @chrome-bg; border-bottom: 1px solid @chrome-border; }'
                          'QToolButton { padding: 4px 10px; border: 1px solid @chrome-border;'
                          ' border-radius: 6px; color: @fg; background: @editor-bg; }'
                          'QToolButton:hover { background: @toolbar-hover-bg; }'
                          'QToolButton:checked { background: @toolbar-checked-bg;'
                          ' border-color: @toolbar-checked-border; font-weight: 600; }'
                          'QLabel { color: @fg-muted; background: transparent; padding: 0 4px; }')
        self.split_controls.hide()
        main_layout.addWidget(self.split_controls)

        # 全局书签栏槽（分屏时显示，将全局书签与双侧独立工作台清晰分层）
        self._global_bookmark_slot = QWidget(self)
        self._global_bookmark_slot.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)
        self._global_bookmark_slot.setFixedHeight(menu_bar_height)
        self._global_bookmark_layout = QVBoxLayout(self._global_bookmark_slot)
        self._global_bookmark_layout.setContentsMargins(0, 0, 0, 0)
        self._global_bookmark_layout.setSpacing(0)
        self._global_bookmark_slot.hide()
        main_layout.addWidget(self._global_bookmark_slot)

        # 主分割器：单屏含 [左侧工作台]，分屏含 [左侧独立工作台, 右侧独立工作台]
        self.splitter = ResizableSplitter()
        self.splitter.setOrientation(Qt.Horizontal)
        self.splitter.setHandleWidth(8)
        self.splitter.setStretchFactor(0, 1)

        from PyQt5.QtWidgets import QStackedWidget
        self.content_stack = QStackedWidget()
        _theme.bind_style(self.content_stack, "background: @editor-bg;")
        self.content_stack.setAutoFillBackground(True)
        self.content_stack.setMinimumWidth(0)

        # 左侧工作台：单屏 = 标签栏 ↔ 无缝地址栏 → 书签栏 → 文件列表；分屏 = 标签栏 ↔ 无缝地址栏 → 文件列表
        self._left_pane_widget = QWidget()
        self._left_pane_widget.setMinimumWidth(0)
        _theme.bind_style(self._left_pane_widget, "background: @editor-bg;")
        left_pane_layout = QVBoxLayout(self._left_pane_widget)
        left_pane_layout.setContentsMargins(0, 0, 0, 0)
        left_pane_layout.setSpacing(0)
        left_pane_layout.addWidget(tab_bar_container)

        self._docked_pathbar_tab = None
        self._docked_pathbar_widget = None
        self._single_pathbar_slot = QWidget(self._left_pane_widget)
        self._single_pathbar_slot.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)
        _theme.bind_style(self._single_pathbar_slot, "background: @toolbar-surface-bg;")
        self._single_pathbar_layout = QVBoxLayout(self._single_pathbar_slot)
        self._single_pathbar_layout.setContentsMargins(0, 0, 0, 0)
        self._single_pathbar_layout.setSpacing(0)
        self._single_pathbar_slot.hide()
        left_pane_layout.addWidget(self._single_pathbar_slot)

        self._single_bookmark_slot = QWidget(self._left_pane_widget)
        self._single_bookmark_slot.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)
        self._single_bookmark_slot.setFixedHeight(menu_bar_height)
        _theme.bind_style(self._single_bookmark_slot, "background: @toolbar-surface-bg;")
        self._single_bookmark_layout = QVBoxLayout(self._single_bookmark_slot)
        self._single_bookmark_layout.setContentsMargins(0, 0, 0, 0)
        self._single_bookmark_layout.setSpacing(0)
        self._single_bookmark_layout.addWidget(self.menu_bar)
        left_pane_layout.addWidget(self._single_bookmark_slot)
        self._single_bookmark_slot.setVisible(self.config.get('show_bookmark_bar', True))
        left_pane_layout.addWidget(self.content_stack, 1)

        self.content_stack.currentChanged.connect(self._sync_single_pane_pathbar)
        self.content_stack.widgetRemoved.connect(lambda _idx: self._sync_single_pane_pathbar())

        self.splitter.addWidget(self._left_pane_widget)
        self.splitter.setCollapsible(0, False)

        # 右侧独立工作台（默认隐藏，分屏时插入 splitter 索引 1）：标签栏 ↔ 无缝地址栏 → 文件列表
        self.split_content_stack = QStackedWidget()
        _theme.bind_style(self.split_content_stack, "background: @editor-bg;")
        self.split_content_stack.setAutoFillBackground(True)
        self.split_content_stack.setMinimumWidth(0)
        self.split_content_stack.setVisible(False)

        self._right_pane_widget = QWidget()
        self._right_pane_widget.setMinimumWidth(0)
        _theme.bind_style(self._right_pane_widget, "background: @editor-bg;")
        right_pane_layout = QVBoxLayout(self._right_pane_widget)
        right_pane_layout.setContentsMargins(0, 0, 0, 0)
        right_pane_layout.setSpacing(0)
        right_pane_layout.addWidget(right_tab_bar_container)
        right_pane_layout.addWidget(self.split_content_stack, 1)
        self._right_pane_widget.setVisible(False)

        # 右侧 AI 聊天面板（延迟加载，点击 🤖 按钮后才创建）
        self.chat_panel = None  # 延迟创建
        right_width = int(1200 * self.dpi_scale)
        self.splitter.setSizes([right_width, 0])
    
        # 将分割器添加到主容器（stretch=1 确保内容区独占剩余垂直空间）
        main_layout.addWidget(self.splitter, 1)
        
        # 将内容布局添加到主容器
        container_layout.addLayout(main_layout)
        
        # 设置主容器为中心部件
        self.setCentralWidget(main_container)
        if self._use_native_titlebar:
            self._native_titlebar = NativeTitlebar(self)
            self._native_titlebar.start()

        # 性能优化：延迟加载固定标签页（移到 _delayed_initialization）
        # 先检查是否有固定标签或缓存标签，如果没有才添加默认标签页
        has_content = bool(
            self.config.get("pinned_tabs", []) or 
            (self.config.get("enable_cache_tabs", True)
             and (self.config.get("cached_tabs", []) or self.config.get("tab_session", {}).get('groups')))
        )
        if not has_content:
            # 没有固定标签也没有缓存标签，才添加默认的主目录标签
            self.add_new_tab(QDir.homePath())
        
        # 连接信号
        self.open_path_signal.connect(self.handle_open_path_from_instance)
        
        # 性能优化：单实例服务器和Explorer监听移到延迟初始化
    
    def resizeEvent(self, event):
        """窗口大小改变事件"""
        super().resizeEvent(event)
        self._resize_tools_button()
        titlebar = getattr(self, '_native_titlebar', None)
        if titlebar is not None:
            titlebar.update_caption_width()
        if _active_toasts:
            _position_toasts()

    def moveEvent(self, event):
        super().moveEvent(event)
        if _active_toasts:
            _position_toasts()

    def showEvent(self, event):
        super().showEvent(event)
        titlebar = getattr(self, '_native_titlebar', None)
        if titlebar is not None:
            QTimer.singleShot(0, titlebar.update_caption_width)

    def _bring_to_front(self):
        """强制将窗口置顶并获取焦点（兼容 Windows 防偷焦机制）"""
        # 记录当前最大化状态：Win32 激活调用有时会意外取消最大化
        was_maximized = self.isMaximized()
        # 最小化时先恢复
        if self.isMinimized():
            self.showNormal()
        try:
            import ctypes
            user32 = ctypes.windll.user32
            hwnd = int(self.winId())
            # AttachThreadInput 技巧：临时附加到前台线程，绕过 Windows 偷焦保护
            fg_hwnd = user32.GetForegroundWindow()
            fg_tid = user32.GetWindowThreadProcessId(fg_hwnd, None)
            my_tid = ctypes.windll.kernel32.GetCurrentThreadId()
            attached = False
            if fg_tid and fg_tid != my_tid:
                user32.AttachThreadInput(fg_tid, my_tid, True)
                attached = True
            user32.BringWindowToTop(hwnd)
            user32.SetForegroundWindow(hwnd)
            if attached:
                user32.AttachThreadInput(fg_tid, my_tid, False)
        except Exception:
            pass
        # Qt 层兜底
        self.activateWindow()
        self.raise_()
        # Win32 激活调用有时会使最大化窗口还原；50ms 后检查并恢复
        if was_maximized:
            from PyQt5.QtCore import QTimer
            QTimer.singleShot(50, lambda: self.showMaximized() if not self.isMaximized() else None)

    def handle_open_path_from_instance(self, path):
        """处理从其他实例接收到的路径（在主线程中）"""
        if not path:
            self._bring_to_front()
            return
        pending = getattr(self, '_open_path_workers', None)
        if pending is None:
            pending = self._open_path_workers = set()
        if len(pending) >= 16:
            show_toast(self, tr("提示"), tr("路径请求过多，请稍后重试"), level="warning")
            return
        worker = OpenPathWorker(path, self)
        pending.add(worker)
        worker.completed.connect(self._open_instance_path_ready)
        worker.finished.connect(self._open_instance_path_finished)
        worker.start()
        _retain_thread_until_finished(worker)

    def _open_instance_path_finished(self):
        self._open_path_workers.discard(self.sender())

    def _open_instance_path_ready(self, path, error):
        if error:
            show_toast(self, tr("错误"), tr("无法打开路径: {}").format(error), level="warning")
            return
        existing_index = self.find_tab_index_by_path(path)
        if existing_index >= 0:
            debug_print(f"[MainWindow] Path already open, focus tab: {path}")
            self.tab_widget.setCurrentIndex(existing_index)
        else:
            debug_print(f"[MainWindow] Opening path in new tab: {path}")
            self.add_new_tab(path)
        # 强制置顶窗口（使用 Win32 API 绕过 Windows 偷焦保护）
        self._bring_to_front()
    
    def _restore_startup_tabs(self):
        session = self.config.get('tab_session')
        if self.config.get('enable_cache_tabs', True) and session:
            if SessionController.valid_workspace(session):
                failures = self._append_workspace_groups(session['groups'])
                self._restore_workspace_side(session)
                if failures:
                    show_toast(self, tr("工作区"), tr("部分目录无法打开") + ': ' + '\n'.join(failures), level="warning")
                return
            debug_print("[Session] Invalid saved layout; using legacy session fields")
        debug_print(f"[App] 启动时标签页数: {self.tab_widget.count()}")
        
        # 延迟加载固定标签页
        try:
            has_pinned = self.load_pinned_tabs()
            debug_print(f"[App] 加载固定标签后标签页数: {self.tab_widget.count()}")
            if has_pinned:
                debug_print(tr("[App] 已加载固定标签页"))
        except Exception as e:
            debug_print(f"[Performance] Failed to load pinned tabs: {e}")
        
        # 恢复缓存的标签页
        try:
            if self.config.get("enable_cache_tabs", True):
                cached_tabs = self.config.get("cached_tabs", [])
                debug_print(f"[App] 待恢复的缓存标签页数: {len(cached_tabs)}")
                if cached_tabs:
                    debug_print(f"[App] 恢复 {len(cached_tabs)} 个缓存标签页")
                    for tab_info in cached_tabs:
                        path = tab_info.get('path', '')
                        if path:
                            # 懒加载：恢复的缓存标签不逐个激活，后台标签首次可见时才导航
                            self.add_new_tab(
                                path,
                                is_shell=tab_info.get('is_shell', False), activate=False,
                                bookmark_group_color=(
                                    tab_info.get('bookmark_group_color', '')
                                    or tab_info.get('tab_group_separator_color', '')
                                ),
                                tab_group_separator_after=tab_info.get('tab_group_separator_after', False),
                                tab_group_separator_color=tab_info.get('tab_group_separator_color', ''),
                                tab_group_separator_name=tab_info.get('tab_group_separator_name', ''),
                                tab_group_name=tab_info.get('tab_group_name', ''),
                                tab_group_collapsed=bool(tab_info.get('tab_group_collapsed', False)),
                            )
                    debug_print(f"[App] 恢复缓存标签后标签页数: {self.tab_widget.count()}")
                else:
                    # 没有缓存标签且没有固定标签，现在添加默认标签
                    if self.tab_widget.count() == 0:
                        debug_print(tr("[App] 没有缓存和固定标签，添加默认主目录标签"))
                        self.add_new_tab(QDir.homePath())
        except Exception as e:
            debug_print(f"[Performance] Failed to restore cached tabs: {e}")
            # 如果恢复失败且当前没有标签，添加默认标签
            if self.tab_widget.count() == 0:
                self.add_new_tab(QDir.homePath())

        # 恢复右侧分屏组（若上次退出/崩溃时处于分屏状态）
        try:
            if self._restore_split_session():
                debug_print(tr("[App] 已恢复右侧分屏组"))
        except Exception as e:
            debug_print(f"[Performance] Failed to restore split session: {e}")

        if self._restore_last_active_tab():
            debug_print(tr("[App] 已恢复上次激活的标签页"))

    def _delayed_initialization(self):
        """延迟初始化非关键功能（性能优化）"""
        debug_print("[Performance] Starting delayed initialization...")
        self.is_restoring = True
        self._update_window_title()
        with self._batch_tab_restore():
            self._restore_startup_tabs()
        self._startup_session_pending = False

        # 延迟启动实例服务器
        try:
            self.start_instance_server()
        except Exception as e:
            debug_print(f"[Performance] Failed to start instance server: {e}")
        
        # 延迟启动Explorer监听（如果启用）
        try:
            if self.config.get("enable_explorer_monitor", True):
                from PyQt5.QtCore import QTimer
                # 再延迟500ms启动Explorer监听，避免影响启动速度
                QTimer.singleShot(500, self.start_explorer_monitor)
        except Exception as e:
            debug_print(f"[Performance] Failed to start explorer monitor: {e}")

        self.save_session_snapshot(immediate=True)
        
        # 恢复 AI 聊天面板的显示状态（如果配置为显示）
        try:
            chat_config = self.config.get("ai_chat", {})
            panel_visible = chat_config.get("panel_visible", False)
            if ENABLE_AI_MCP and panel_visible:
                # 用户上次关闭时 AI 面板是可见的，现在创建并显示它
                self._ensure_chat_panel_created()
                self.chat_panel.setVisible(True)
                if hasattr(self, 'ai_chat_btn'):
                    self.ai_chat_btn.setChecked(True)
                # 设置面板宽度
                ai_panel_width = int(chat_config.get("panel_width", 360) * self.dpi_scale)
                sizes = self.splitter.sizes()
                total = sum(sizes)
                self.splitter.setSizes([total - ai_panel_width, ai_panel_width])
        except Exception as e:
            debug_print(f"[Performance] Failed to restore chat panel: {e}")
        
        # 恢复完成：取消恢复状态并更新标题
        self.is_restoring = False
        # 使用当前标签路径刷新标题
        try:
            current_tab = self.get_current_tab_widget()
            current_path = getattr(current_tab, 'current_path', None)
        except Exception:
            current_path = None
        self._update_window_title(current_path)
        self._warn_recovered_data_files()
        from PyQt5.QtCore import QTimer as _StartupTimer
        _StartupTimer.singleShot(5000, self._repair_startup_shortcut)
        if hasattr(self, '_ensure_preview_host'):
            _StartupTimer.singleShot(3000, self._ensure_preview_host)
        MainWindow._mark_startup_phase(self, 'session_restored')
        debug_print("[Performance] Delayed initialization completed")
    
    def start_instance_server(self):
        """实例服务在创建窗口前取得配置写入权，由启动入口管理。"""
        coordinator = getattr(self, '_instance_coordinator', None)
        if coordinator is not None:
            coordinator.set_receiver(self.open_path_signal.emit)
    
    def start_explorer_monitor(self):
        """启动Explorer窗口监听（优化版）"""
        # 检查配置是否启用
        if not self.config.get("enable_explorer_monitor", True):
            debug_print("[Explorer Monitor] Monitoring disabled in config")
            return
        
        if not HAS_PYWIN:
            debug_print("[Explorer Monitor] Windows API not available, monitoring disabled")
            return
        
        # 获取监听间隔配置（默认2秒，更轻量）
        self.monitor_interval = self.config.get("explorer_monitor_interval", 2.0)
        debug_print(f"[Explorer Monitor] Will start monitoring in 3 seconds (interval: {self.monitor_interval}s)...")
        self.explorer_monitoring = False
        self.known_explorer_windows = set()  # 记录已知的Explorer窗口
        self.last_check_time = 0  # 上次检查时间
        
        # 延迟启动监听，确保主窗口完全初始化
        from PyQt5.QtCore import QTimer
        QTimer.singleShot(3000, self._start_monitor_thread)
    
    def _start_monitor_thread(self):
        """实际启动监听线程（延迟调用）"""
        if self.monitor_thread and self.monitor_thread.is_alive():
            debug_print("[Explorer Monitor] Monitor thread already running")
            return

        try:
            self.monitor_our_window = int(self.winId())  # 记录我们自己的窗口句柄
            self.explorer_monitoring = True
            debug_print("[Explorer Monitor] Starting Explorer window monitoring...")
            
            # 启动监听线程
            monitor_thread = threading.Thread(target=self._explorer_monitor_loop, daemon=True)
            self.monitor_thread = monitor_thread
            monitor_thread.start()
        except Exception as e:
            debug_print(f"[Explorer Monitor] Failed to start: {e}")
    
    def stop_explorer_monitor(self):
        """停止Explorer窗口监听"""
        self.explorer_monitoring = False
        self.known_explorer_windows.clear()
        debug_print("[Explorer Monitor] Stopped")
    
    def _explorer_monitor_loop(self):
        """Explorer窗口监听循环：优先响应窗口显示事件，钩子不可用时按间隔轮询。"""
        pythoncom_initialized = False
        show_hook = None
        try:
            try:
                import pythoncom
                pythoncom.CoInitialize()
                pythoncom_initialized = True
            except Exception as e:
                debug_print(f"[Explorer Monitor] COM init failed: {e}")

            # 首先记录所有已存在的Explorer窗口
            def enum_windows_callback(hwnd, _):
                try:
                    class_name = win32gui.GetClassName(hwnd)
                    # CabinetWClass: 标准Explorer窗口
                    # ExploreWClass: 另一种Explorer窗口类型（如通过"打开文件夹"打开的）
                    if class_name in ("CabinetWClass", "ExploreWClass"):
                        if win32gui.IsWindowVisible(hwnd):
                            self.known_explorer_windows.add(hwnd)
                except Exception:
                    pass
                return True
            
            win32gui.EnumWindows(enum_windows_callback, None)
            debug_print(f"[Explorer Monitor] Found {len(self.known_explorer_windows)} existing Explorer windows")
            show_hook = self._create_explorer_show_hook()
            # 事件驱动时仍保留低频全量扫描兜底
            fallback_interval = max(10.0, float(self.monitor_interval)) if show_hook else self.monitor_interval
            debug_print(f"[Explorer Monitor] Mode: {'event-driven' if show_hook else 'polling'}, "
                        f"scan interval: {fallback_interval}s")
            
            while self.explorer_monitoring:
                if show_hook:
                    triggered = self._wait_explorer_show_event(show_hook, fallback_interval)
                    if not self.explorer_monitoring:
                        break
                    if triggered:
                        # 给新窗口一点时间设置标题和位置
                        time.sleep(0.1)
                        show_hook['pending'].clear()
                else:
                    time.sleep(self.monitor_interval)
                    # 防抖：如果距离上次检查太近，跳过
                    if time.time() - self.last_check_time < self.monitor_interval * 0.8:
                        continue
                
                self.last_check_time = time.time()
                current_explorer_windows = set()
                
                def check_windows_callback(hwnd, _):
                    try:
                        class_name = win32gui.GetClassName(hwnd)
                        # CabinetWClass: 标准Explorer窗口
                        # ExploreWClass: 另一种Explorer窗口类型
                        if class_name in ("CabinetWClass", "ExploreWClass"):
                            if win32gui.IsWindowVisible(hwnd):
                                current_explorer_windows.add(hwnd)
                    except Exception:
                        pass
                    return True
                
                win32gui.EnumWindows(check_windows_callback, None)
                
                # 找出新增的窗口
                new_windows = current_explorer_windows - self.known_explorer_windows
                
                # 优化：如果没有新窗口，直接跳过处理
                if not new_windows:
                    self.known_explorer_windows = current_explorer_windows
                    continue
                
                debug_print(f"[Explorer Monitor] Detected {len(new_windows)} new Explorer window(s)")
                
                for hwnd in new_windows:
                    # 检查是否是我们自己的窗口（避免误捕获嵌入的Explorer控件）
                    try:
                        # 获取窗口标题
                        title = win32gui.GetWindowText(hwnd)
                        
                        debug_print(f"[Explorer Monitor] Checking window: {hwnd} - {title}")
                        
                        # 检查窗口标题是否为控制面板或其子项
                        if (title in [tr('控制面板'), 'Control Panel'] or 
                            title.startswith(tr('控制面板\\')) or title.startswith(tr('控制面板 - ')) or 
                            title.startswith('Control Panel\\') or title.startswith('Control Panel - ') or
                            tr('\\控制面板\\') in title):
                            debug_print(f"[Explorer Monitor] Control Panel detected by title, keeping original window")
                            continue
                        
                        # 只排除明确是我们应用的主窗口，不要误排除路径中包含TabEx的Explorer窗口
                        # 只匹配带版本号的程序标题，避免排除名称以 TabEx 开头的文件夹。
                        if title.startswith(("TabEx v", "TabExplorer v")):
                            debug_print(f"[Explorer Monitor] Skipping our main window: {title}")
                            continue
                        
                        # 获取窗口的父窗口，如果父窗口是我们的应用，则跳过
                        try:
                            parent = win32gui.GetParent(hwnd)
                            if parent == self.monitor_our_window:
                                debug_print(f"[Explorer Monitor] Skipping child window")
                                continue
                        except Exception:
                            pass
                        
                        debug_print(f"[Explorer Monitor] New Explorer window detected: {hwnd} - {title}")
                        # 先隐藏外部窗口，避免在读取路径和嵌入期间闪现；不接管时恢复显示
                        hidden = self._set_external_explorer_visible(hwnd, False)
                        handed_off = False
                        try:
                            path = self._get_explorer_path(hwnd)

                            if path:
                                debug_print(f"[Explorer Monitor] ✓ Path: {path}")

                                # 控制面板及其子目录直接在原窗口打开，不拦截
                                if self._is_control_panel_path_for_monitor(path):
                                    debug_print(f"[Explorer Monitor] Control Panel detected, keeping original window")
                                    continue

                                # 非控制面板路径，发送信号并关闭原窗口
                                self.open_path_signal.emit(path)
                                handed_off = True
                                time.sleep(0.2)
                                try:
                                    win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
                                    debug_print(f"[Explorer Monitor] ✓ Closed original Explorer (hwnd={hwnd})")
                                except Exception as e:
                                    debug_print(f"[Explorer Monitor] ✗ Failed to close: {e}")
                            else:
                                debug_print(f"[Explorer Monitor] ✗ Could not get path from {hwnd}")
                        finally:
                            if hidden and not handed_off:
                                self._set_external_explorer_visible(hwnd, True)
                    
                    except Exception as e:
                        debug_print(f"[Explorer Monitor] Error processing window {hwnd}: {e}")
                
                # 更新已知窗口列表
                self.known_explorer_windows = current_explorer_windows
                
        except Exception as e:
            debug_print(f"[Explorer Monitor] Monitor loop error: {e}")
            import traceback
            traceback.print_exc()
        finally:
            if show_hook:
                show_hook['user32'].UnhookWinEvent(show_hook['handle'])
            self.explorer_monitoring = False
            self.known_explorer_windows.clear()
            self.monitor_thread = None
            if pythoncom_initialized:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass
    
    def _create_explorer_show_hook(self):
        """在监听线程上订阅 EVENT_OBJECT_SHOW，开启 Explorer 顶层窗口时置位 pending。"""
        try:
            wt = ctypes.wintypes
            user32 = ctypes.WinDLL('user32', use_last_error=True)
            proc_type = ctypes.WINFUNCTYPE(None, wt.HANDLE, wt.DWORD, wt.HWND, wt.LONG, wt.LONG, wt.DWORD, wt.DWORD)
            user32.SetWinEventHook.argtypes = (wt.DWORD, wt.DWORD, wt.HMODULE, proc_type, wt.DWORD, wt.DWORD, wt.DWORD)
            user32.SetWinEventHook.restype = wt.HANDLE
            user32.UnhookWinEvent.argtypes = (wt.HANDLE,)
            user32.GetClassNameW.argtypes = (wt.HWND, wt.LPWSTR, ctypes.c_int)
            user32.MsgWaitForMultipleObjects.argtypes = (wt.DWORD, ctypes.c_void_p, wt.BOOL, wt.DWORD, wt.DWORD)
            user32.PeekMessageW.argtypes = (ctypes.POINTER(wt.MSG), wt.HWND, ctypes.c_uint, ctypes.c_uint, ctypes.c_uint)
            pending = threading.Event()
            class_buffer = ctypes.create_unicode_buffer(32)

            def on_show(_hook, _event, hwnd, id_object, id_child, _thread, _time):
                if id_object == 0 and id_child == 0 and hwnd:
                    if user32.GetClassNameW(hwnd, class_buffer, 32) and class_buffer.value in ("CabinetWClass", "ExploreWClass"):
                        pending.set()

            callback = proc_type(on_show)
            # EVENT_OBJECT_SHOW；WINEVENT_OUTOFCONTEXT(0) | WINEVENT_SKIPOWNPROCESS(2)
            handle = user32.SetWinEventHook(0x8002, 0x8002, None, callback, 0, 0, 0x0002)
            if not handle:
                debug_print(f"[Explorer Monitor] SetWinEventHook failed err={ctypes.get_last_error()}")
                return None
            return {'user32': user32, 'handle': handle, 'callback': callback, 'pending': pending}
        except Exception as e:
            debug_print(f"[Explorer Monitor] Show hook unavailable: {e}")
            return None

    def _wait_explorer_show_event(self, show_hook, timeout_s):
        """泵消息等待窗口显示事件；返回 True 表示有新 Explorer 窗口。"""
        user32 = show_hook['user32']
        pending = show_hook['pending']
        msg = ctypes.wintypes.MSG()
        deadline = time.monotonic() + timeout_s
        while self.explorer_monitoring and not pending.is_set():
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                return False
            # QS_ALLINPUT；分片等待以便及时响应停止请求
            user32.MsgWaitForMultipleObjects(0, None, False, int(min(remaining, 0.25) * 1000), 0x04FF)
            while user32.PeekMessageW(ctypes.byref(msg), None, 0, 0, 1):
                user32.TranslateMessage(ctypes.byref(msg))
                user32.DispatchMessageW(ctypes.byref(msg))
        return pending.is_set()

    @staticmethod
    def _set_external_explorer_visible(hwnd, visible):
        try:
            win32gui.ShowWindow(hwnd, win32con.SW_SHOW if visible else win32con.SW_HIDE)
            return True
        except Exception as e:
            debug_print(f"[Explorer Monitor] ShowWindow({visible}) failed for {hwnd}: {e}")
            return False

    def _get_explorer_path(self, hwnd):
        """通过COM接口获取Explorer窗口的当前路径"""
        try:
            # 使用Shell.Application COM对象
            import win32com.client
            
            # 多次尝试获取路径（有时窗口刚打开时COM对象还没准备好）
            for attempt in range(3):
                try:
                    shell = win32com.client.Dispatch("Shell.Application")
                    
                    # 遍历所有打开的Explorer窗口
                    for window in shell.Windows():
                        try:
                            # 获取窗口句柄
                            window_hwnd = window.HWND
                            
                            if window_hwnd == hwnd:
                                # 先尝试获取 LocationName，用于识别控制面板
                                location_name = None
                                try:
                                    location_name = window.LocationName
                                    debug_print(f"[Explorer Monitor] LocationName: {location_name}")
                                except Exception:
                                    pass
                                
                                # 获取当前路径
                                location = window.LocationURL
                                
                                debug_print(f"[Explorer Monitor] LocationURL: {location}")
                                return _explorer_location_to_path(location, location_name)
                        except Exception as e:
                            debug_print(f"[Explorer Monitor] Error accessing window properties: {e}")
                            continue
                    
                    # 如果第一次没找到，等待一下再试
                    if attempt < 2:
                        time.sleep(0.2)
                        
                except Exception as e:
                    debug_print(f"[Explorer Monitor] Attempt {attempt + 1} failed: {e}")
                    if attempt < 2:
                        time.sleep(0.2)
            
            return None
            
        except Exception as e:
            debug_print(f"[Explorer Monitor] Error getting path: {e}")
            import traceback
            traceback.print_exc()
            return None

    def closeEvent(self, event):
        """窗口关闭：仍有不可中断的任务时拒绝关闭；否则按顺序保存状态并释放后台资源。"""
        if self._close_blocked():
            event.ignore()
            return
        self._interrupt_transient_workers()
        self._persist_state_on_close()
        self._stop_mcp_server()
        self._stop_preview_host()
        self._stop_background_services()
        self._stop_window_timers()
        self._cleanup_tabs_on_close()
        super().closeEvent(event)

    def _close_blocked(self):
        """检查是否有必须先结束的任务；需要阻止关闭时提示用户并返回 True。"""
        basket = getattr(self, '_file_basket', None)
        if basket is not None and basket.cancel_checksum():
            show_toast(self, tr("文件收集篮"), tr("正在取消校验，请稍后退出。"), level="warning")
            return True
        chat = getattr(self, 'chat_panel', None)
        if chat is not None and chat.has_running_actions():
            chat.cancel_actions()
            show_toast(self, tr("提示"), tr("AI 文件操作正在结束，请稍后再退出"), level="warning")
            return True
        if getattr(self, '_diagnostic_export_worker', None) is not None:
            show_toast(self, tr("提示"), tr("诊断包正在导出，请完成后再退出"), level="warning")
            return True
        panel = getattr(self, '_file_task_panel', None)
        if panel is not None and panel.has_running_tasks():
            self.show_file_tasks()
            show_toast(self, tr("提示"), tr("仍有文件任务运行，请等待完成或取消任务后再退出"), level="warning")
            return True
        return False

    def _interrupt_transient_workers(self):
        """关闭比较、搜索、截图等临时窗口，并通知短任务线程尽快结束。"""
        comparison = getattr(self, '_directory_compare_dialog', None)
        if comparison is not None:
            comparison.close()
        quick_find = getattr(self, '_quick_find_worker', None)
        if quick_find is not None:
            quick_find.requestInterruption()
            self._quick_find_worker = None
        folder_size = getattr(self, '_folder_size_worker', None)
        if folder_size is not None:
            folder_size.requestInterruption()
            self._folder_size_worker = None
        for worker in getattr(self, '_open_path_workers', ()):
            worker.requestInterruption()
        try:
            app = QApplication.instance()
            if app:
                app.removeEventFilter(self)
        except Exception as e:
            debug_print(f"Error removing app event filter: {e}")

        if hasattr(self, 'search_dialogs'):
            for dlg in list(self.search_dialogs):
                try:
                    dlg.close()
                except Exception as e:
                    debug_print(f"Error closing search dialog: {e}")
            self.search_dialogs = []

        if self.chat_panel is not None:
            try:
                self.chat_panel.cleanup()
            except Exception as e:
                debug_print(f"Error cleaning chat panel: {e}")

        screenshot = getattr(self, 'screenshot', None)
        if screenshot is not None:
            screenshot.shutdown()

    def _persist_state_on_close(self):
        self._save_frequent_dirs()

        # 先保存会话快照（此时分屏仍处于激活态，确保 split_session 被正确持久化）；
        # 若先合并分屏再保存，_split_active 会被清为 False 导致分屏状态丢失、重启无法恢复
        try:
            self.save_session_snapshot(immediate=True)
        except Exception as e:
            debug_print(f"Error caching tabs: {e}")

        # 保存快照后再合并分屏回左侧，使右侧标签随主流程正常清理
        if getattr(self, '_split_active', False):
            try:
                self._merge_split_back()
            except Exception as e:
                debug_print(f"Error merging split back: {e}")

        try:
            _search_cache.clear()
            debug_print(tr("[App] 程序关闭，已清除搜索缓存"))
        except Exception as e:
            debug_print(f"Error clearing search cache: {e}")

    def _stop_background_services(self):
        """停止单实例服务器、Explorer 监听和快捷键钩子，并等待对应线程退出。"""
        self.server_running = False
        warmup = getattr(self, '_shell_warmup', None)
        if warmup is not None:
            warmup.stop()
        if getattr(self, 'server_socket', None) is not None:
            try:
                self.server_socket.close()
            except Exception as e:
                debug_print(f"Error closing server socket: {e}")

        if self.server_thread and self.server_thread.is_alive():
            try:
                self.server_thread.join(timeout=1.5)
            except Exception as e:
                debug_print(f"Error waiting for server thread: {e}")
        self.server_thread = None

        try:
            self.stop_explorer_monitor()
        except Exception as e:
            debug_print(f"Error stopping explorer monitor: {e}")

        if self.monitor_thread and self.monitor_thread.is_alive():
            try:
                self.monitor_thread.join(timeout=max(1.5, float(getattr(self, 'monitor_interval', 2.0)) + 0.5))
            except Exception as e:
                debug_print(f"Error waiting for monitor thread: {e}")
        self.monitor_thread = None

        try:
            self._stop_shortcut_listener()
        except Exception as e:
            debug_print(f"Error stopping shortcut hook: {e}")

    def _stop_window_timers(self):
        for timer_name in (
            '_shortcut_timer',
            '_session_snapshot_debounce_timer',
            '_session_snapshot_timer',
            '_housekeeping_timer',
            '_tab_hibernate_timer',
            '_update_check_timer',
            '_resource_usage_timer',
            '_config_save_timer',
            '_diagnostic_timer',
        ):
            timer = getattr(self, timer_name, None)
            if timer:
                try:
                    timer.stop()
                except Exception:
                    pass

    def _cleanup_tabs_on_close(self):
        """停止所有标签页中的定时器并释放 COM 对象。"""
        try:
            for i in range(self.tab_widget.count()):
                tab = self.get_tab_widget(i)
                if hasattr(tab, 'cleanup'):
                    try:
                        tab.cleanup()
                    except Exception as cleanup_error:
                        debug_print(f"Error cleaning tab resources: {cleanup_error}")
                if hasattr(tab, '_path_sync_timer') and tab._path_sync_timer:
                    tab._path_sync_timer.stop()
                    tab._path_sync_timer.deleteLater()
                if hasattr(tab, 'explorer'):
                    try:
                        tab.explorer.clear()
                    except Exception:
                        pass
        except Exception as e:
            debug_print(f"Error stopping timers: {e}")

    def open_bookmark_node(self, node):
        if not isinstance(node, dict):
            return
        self._last_bookmark_node_id = node.get('id')
        if self._is_group_separator_node(node):
            show_toast(self, tr("提示"), tr("该分组为分隔标记，不打开路径"), level="info")
            return
        group_color = self._bookmark_effective_colors.get(node.get('id'))
        self.open_bookmark_url(node.get('url', ''), group_color=group_color, bookmark_node_id=node.get('id'))

    def open_bookmark_url(self, url, group_color=None, bookmark_node_id=None):
        # 支持 file:///、file://、shell: 路径和本地绝对路径
        from urllib.parse import unquote
        target_tw = self.get_active_group_tabwidget()
        if url.startswith('file:'):
            # 处理各种file URL格式
            if url.startswith('file://///'):
                # UNC路径: file://///server/share/... -> \\server\share\...
                local_path = '\\\\' + unquote(url[10:]).replace('/', '\\')
            elif url.startswith('file:////'):
                # UNC路径: file:////server/share/... -> \\server\share\...
                local_path = '\\\\' + unquote(url[9:]).replace('/', '\\')
            elif url.startswith('file:///'):
                # 本地路径: file:///C:/... -> C:\...
                local_path = unquote(url[8:])
                if os.name == 'nt' and local_path.startswith('/'):
                    local_path = local_path[1:]
                local_path = local_path.replace('/', '\\')
            else:
                # file://server/share/... -> \\server\share\...
                local_path = '\\\\' + unquote(url[7:]).replace('/', '\\')
            
            # 检查是否是 shell: 路径
            if local_path.startswith('shell:'):
                self.add_new_tab(local_path, is_shell=True, target_tabwidget=target_tw,
                                 bookmark_group_color=group_color, bookmark_source_node_id=bookmark_node_id)
            elif _tab_target_available(local_path):
                self.add_new_tab(local_path, target_tabwidget=target_tw,
                                 bookmark_group_color=group_color, bookmark_source_node_id=bookmark_node_id)
            else:
                show_toast(self, tr("路径错误"), tr("路径不存在: {}").format(local_path), level="warning")
        elif url.startswith('shell:'):
            # shell:OneDrive 解析为真实路径（避免Shell.Explorer无法正确显示内容）
            if url.lower() == 'shell:onedrive':
                onedrive_path = os.environ.get('OneDrive', '')
                if onedrive_path and os.path.exists(onedrive_path):
                    self.add_new_tab(onedrive_path, target_tabwidget=target_tw,
                                     bookmark_group_color=group_color, bookmark_source_node_id=bookmark_node_id)
                else:
                    show_toast(self, tr("路径错误"), tr("未找到 OneDrive 文件夹"), level="warning")
            else:
                self.add_new_tab(url, is_shell=True, target_tabwidget=target_tw,
                                 bookmark_group_color=group_color, bookmark_source_node_id=bookmark_node_id)
        elif os.path.isabs(url) and _tab_target_available(url):
            self.add_new_tab(url, target_tabwidget=target_tw,
                             bookmark_group_color=group_color, bookmark_source_node_id=bookmark_node_id)
        else:
            show_toast(self, tr("不支持的书签"), tr("暂不支持打开此类型书签: {}").format(url), level="warning")

    def delete_bookmark_by_id(self, bookmark_id):
        """根据ID删除书签"""
        bm = self.bookmark_manager
        tree = bm.get_tree()
        
        def remove_node(parent_node):
            if 'children' in parent_node:
                parent_node['children'] = [
                    child for child in parent_node['children'] 
                    if child.get('id') != bookmark_id
                ]
                # 递归处理子节点
                for child in parent_node['children']:
                    if child.get('type') == 'folder':
                        remove_node(child)
        
        # 在所有根节点中查找并删除
        for root_key, root_node in tree.items():
            remove_node(root_node)
        
        bm.save_bookmarks()
        # 清除现有菜单并重新填充
        clear_menu(self.menu_bar)
        self.populate_bookmark_bar_menu()
    
    def show_bookmark_context_menu(self, pos, bookmark_id, bookmark_name):
        """显示书签右键菜单"""
        debug_print(f"[DEBUG] show_bookmark_context_menu called: pos={pos}, id={bookmark_id}, name={bookmark_name}")
        self._last_bookmark_node_id = bookmark_id
        node = self._find_bookmark_node_by_id(bookmark_id)
        is_group_separator = self._is_group_separator_node(node)
        menu = QMenu(self)

        if is_group_separator:
            rename_group_action = menu.addAction(tr("重命名分组"))
            collapse_group_action = menu.addAction(
                tr("展开分组") if bool(node.get('group_collapsed', False)) else tr("折叠分组")
            )
            close_group_tabs_action = menu.addAction(tr("关闭该分组标签页"))
            keep_only_group_tabs_action = menu.addAction(tr("仅保留当前分组标签页"))
            menu.addSeparator()
        else:
            rename_group_action = None
            collapse_group_action = None
            close_group_tabs_action = None
            keep_only_group_tabs_action = None

        delete_action = menu.addAction(tr("🗑️ 删除书签"))
        if rename_group_action is not None:
            rename_group_action.triggered.connect(lambda: self.rename_group_bookmark(bookmark_id))
        if collapse_group_action is not None:
            collapse_group_action.triggered.connect(lambda: self.toggle_group_collapsed(bookmark_id))
        if close_group_tabs_action is not None:
            close_group_tabs_action.triggered.connect(lambda: self.close_group_tabs(bookmark_id))
        if keep_only_group_tabs_action is not None:
            keep_only_group_tabs_action.triggered.connect(lambda: self.keep_only_current_group_tabs(bookmark_id))
        delete_action.triggered.connect(lambda: self.confirm_delete_bookmark(bookmark_id, bookmark_name))
        
        debug_print(f"[DEBUG] Showing menu...")
        exec_menu(menu, pos)
        debug_print(f"[DEBUG] Menu closed")

    def confirm_delete_bookmark(self, bookmark_id, bookmark_name):
        """直接删除书签并给出轻量提示"""
        self.delete_bookmark_by_id(bookmark_id)
        show_toast(self, tr("已删除"), tr("书签 '{}' 已删除").format(bookmark_name), level="info")

    def populate_bookmark_bar_menu(self):
        self.ensure_default_icons_on_bookmark_bar()
        clear_menu(self.menu_bar)
        
        bm = self.bookmark_manager
        tree = bm.get_tree()
        bookmark_bar = tree.get('bookmark_bar')
        if not bookmark_bar or 'children' not in bookmark_bar:
            return

        children = bookmark_bar.get('children', [])
        self._bookmark_effective_colors = self._compute_effective_group_colors(children)
        group_member_map = self._count_group_member_map(children)
        open_count_map = self._count_open_tabs_by_group_color()
        hidden_top_level_ids = set()
        group_collapsed = False
        for node in reversed(children):
            if not isinstance(node, dict):
                continue
            if self._is_group_separator_node(node):
                group_collapsed = bool(node.get('group_collapsed', False))
                continue
            if group_collapsed:
                node_id = node.get('id')
                if node_id:
                    hidden_top_level_ids.add(node_id)
        
        # 存储action/menu到节点的映射
        self.bookmark_actions = {}
        self.bookmark_menus = {}  # 存储QMenu到节点的映射
        action_group_colors = {}

        def _clean_bm_label(raw_name, leaf_only=False):
            text = str(raw_name or '').strip()
            for prefix in ('🖥️', '🖥', '🗔', '🗑️', '🗑', '⬇️', '⬇', '📁', '📑', '⭐', '📌'):
                if text.startswith(prefix):
                    text = text[len(prefix):].lstrip()
            if leaf_only and text and ('\\' in text or '/' in text):
                from pathlib import PureWindowsPath
                parts = PureWindowsPath(text).parts
                if parts:
                    text = str(parts[-1])
            return text or str(raw_name or '').strip()

        def _builtin_icon_name(node):
            url = str(node.get('url', '') or '').strip().lower()
            if url == 'shell:mycomputerfolder':
                return 'bm-computer'
            if url == 'shell:desktop':
                return 'menu-workspace'
            if url == 'shell:recyclebinfolder':
                return 'menu-permanent-delete'
            if 'downloads' in url or str(node.get('builtin_id', '')).lower() == 'downloads':
                return 'menu-check-updates'
            return 'user-bookmarks'

        def _create_url_action(parent_widget, node, is_top_level=False):
            is_group_separator = self._is_group_separator_node(node)
            name = _clean_bm_label(node.get('name', ''), leaf_only=(not is_group_separator))
            if is_builtin_bookmark(node):
                action = parent_widget.addAction(name)
                if not is_top_level:
                    _set_action_icon(action, _builtin_icon_name(node))
            elif is_group_separator:
                collapsed = bool(node.get('group_collapsed', False))
                member_count = int(group_member_map.get(node.get('id'), 0))
                open_count = int(open_count_map.get(str(node.get('group_color', '')).strip().lower(), 0))
                badge = tr("成员 {} | 开页 {}").format(member_count, open_count)
                label = f"▸ {name} · {member_count}" if collapsed else name
                action = parent_widget.addAction(label)
                if not is_top_level:
                    _set_action_icon(action, 'view-group')
                action.setToolTip(f"{name} ({badge})")
            else:
                action = parent_widget.addAction(name)
                if not is_top_level:
                    _set_action_icon(action, 'user-bookmarks')
                url = str(node.get('url', '') or '').strip()
                if url:
                    action.setToolTip(url)
            action.triggered.connect(lambda checked, n=node: self.open_bookmark_node(n))
            self.bookmark_actions[action] = node
            return action

        def add_menu_items(parent_menu, node, is_top_level=False):
            if node.get('type') == 'folder':
                folder_name = _clean_bm_label(node.get('name', ''))
                # 顶层书签栏遵循极简排版（Qt QMenuBar 设置图标会隐藏文字），子菜单显示精致矢量图标
                menu_title = f"{folder_name} ▾" if is_top_level else folder_name
                menu = parent_menu.addMenu(menu_title)
                if not is_top_level:
                    _set_action_icon(menu.menuAction(), 'bm-folder')
                _theme.apply_menu_style(menu)
                # 存储QMenu和节点的映射
                self.bookmark_menus[menu] = node
                # 也为QMenu的menuAction存储映射（用于事件过滤）
                self.bookmark_actions[menu.menuAction()] = node
                # 为子菜单安装事件过滤器
                menu.installEventFilter(self)
                for child in node.get('children', []):
                    add_menu_items(menu, child, is_top_level=False)
            elif node.get('type') == 'url':
                _create_url_action(parent_menu, node, is_top_level=is_top_level)

        # 直接在菜单栏顶层添加（Safari 式纯净文字书签栏，告别杂乱 Emoji 与重复图标）
        menubar = self.menu_bar
        # 先添加所有书签和文件夹
        for child in bookmark_bar['children']:
            if child.get('id') in hidden_top_level_ids:
                continue
            if child.get('type') == 'folder':
                add_menu_items(menubar, child, is_top_level=True)
                effective_color = self._bookmark_effective_colors.get(child.get('id'))
                if effective_color and menubar.actions():
                    action_group_colors[menubar.actions()[-1]] = effective_color
            elif child.get('type') == 'url':
                action = _create_url_action(menubar, child, is_top_level=True)
                effective_color = self._bookmark_effective_colors.get(child.get('id'))
                if effective_color:
                    action_group_colors[action] = effective_color

        if hasattr(self.menu_bar, 'set_action_group_colors'):
            self.menu_bar.set_action_group_colors(action_group_colors)
        # 仅显示书签内容，不在菜单栏添加“设置”或“书签管理”入口
    
    def on_menubar_context_menu(self, pos):
        """菜单栏右键菜单处理"""
        menubar = self.menu_bar
        action = menubar.actionAt(pos)
        
        if action and hasattr(self, 'bookmark_actions') and action in self.bookmark_actions:
            node = self.bookmark_actions[action]
            bookmark_id = node.get('id')
            bookmark_name = node.get('name', '')
            
            if not is_builtin_bookmark(node):
                global_pos = menubar.mapToGlobal(pos)
                self.show_bookmark_context_menu(global_pos, bookmark_id, bookmark_name)
    
    def eventFilter(self, obj, event):
        """事件过滤器，处理菜单栏和子菜单的右键菜单"""
        from PyQt5.QtCore import QEvent
        from PyQt5.QtWidgets import QMenu
        from PyQt5.QtGui import QMouseEvent

        if event.type() == QEvent.Show and isinstance(obj, QWidget) and obj.isWindow():
            _theme.apply_window_frame(obj)

        # 处理主菜单栏的右键点击
        if obj == self.menu_bar:
            if event.type() == QEvent.MouseButtonPress:
                debug_print(f"[DEBUG] MenuBar MouseButtonPress, button: {event.button()}, Qt.RightButton: {Qt.RightButton}")
                
                if event.button() == Qt.RightButton:
                    pos = event.pos()
                    action = self.menu_bar.actionAt(pos)
                    
                    debug_print(f"[DEBUG] MenuBar right click at {pos}, action: {action}")
                    
                    if action:
                        debug_print(f"[DEBUG] Action found, has bookmark_actions: {hasattr(self, 'bookmark_actions')}")
                        if hasattr(self, 'bookmark_actions'):
                            debug_print(f"[DEBUG] bookmark_actions count: {len(self.bookmark_actions)}")
                            debug_print(f"[DEBUG] action in bookmark_actions: {action in self.bookmark_actions}")
                    
                    if action and hasattr(self, 'bookmark_actions') and action in self.bookmark_actions:
                        node = self.bookmark_actions[action]
                        bookmark_id = node.get('id')
                        bookmark_name = node.get('name', '')
                        
                        debug_print(f"[DEBUG] Found bookmark: {bookmark_name} (ID: {bookmark_id})")
                        
                        if not is_builtin_bookmark(node):
                            global_pos = self.menu_bar.mapToGlobal(pos)
                            debug_print(f"[DEBUG] Showing context menu at: {global_pos}")
                            self.show_bookmark_context_menu(global_pos, bookmark_id, bookmark_name)
                            return True  # 事件已处理
                    else:
                        debug_print(f"[DEBUG] Action not in bookmark_actions or no bookmark_actions")
        
        # 处理子菜单（文件夹）的右键点击
        elif isinstance(obj, QMenu):
            if event.type() == QEvent.MouseButtonPress:
                debug_print(f"[DEBUG] QMenu MouseButtonPress, button: {event.button()}")
                
                if event.button() == Qt.RightButton:
                    pos = event.pos()
                    action = obj.actionAt(pos)
                    
                    debug_print(f"[DEBUG] QMenu right click at {pos}, action: {action}")
                    
                    if action and hasattr(self, 'bookmark_actions') and action in self.bookmark_actions:
                        node = self.bookmark_actions[action]
                        bookmark_id = node.get('id')
                        bookmark_name = node.get('name', '')
                        
                        debug_print(f"[DEBUG] Found bookmark in submenu: {bookmark_name} (ID: {bookmark_id})")
                        
                        if not is_builtin_bookmark(node):
                            global_pos = obj.mapToGlobal(pos)
                            debug_print(f"[DEBUG] Showing context menu at: {global_pos}")
                            self.show_bookmark_context_menu(global_pos, bookmark_id, bookmark_name)
                            return True  # 事件已处理
                    else:
                        debug_print(f"[DEBUG] Action not in bookmark_actions")
        
        return super().eventFilter(obj, event)
    
    def toggle_explorer_monitor(self, checked):
        """切换Explorer监听功能"""
        self.config["enable_explorer_monitor"] = checked
        self.save_config()
        
        if checked:
            debug_print("[Settings] Enabling Explorer monitoring")
            self.start_explorer_monitor()
        else:
            debug_print("[Settings] Disabling Explorer monitoring")
            self.stop_explorer_monitor()
        
        show_toast(
            self,
            tr("设置已更新"),
            tr("Explorer窗口监听已{}\n{}").format('启用' if checked else '禁用', '新打开的文件管理器窗口将自动嵌入到标签页中' if checked else '新打开的文件管理器窗口将独立显示'),
            level="info",
        )

    def show_bookmark_manager_dialog(self):
        self.bookmark_manager_dialog = BookmarkManagerDialog(self.bookmark_manager, self)
        self.bookmark_manager_dialog.exec_()
        self.bookmark_manager_dialog = None
