"""书签栏：打开、删除、右键菜单与书签栏菜单构建。

由 MainWindow 继承；从 mainwindow.py 拆出，行为不变。"""

import os

from PyQt5.QtWidgets import QMenu

from . import theme as _theme
from ._mainwindow_ref import mainwindow_module as _mw
from .bookmarks import BookmarkManagerDialog, is_builtin_bookmark
from .debuglog import debug_print
from .i18n import tr
from .menus import clear_menu
from .widgets import _set_action_icon


class BookmarkBarMixin:
    def open_bookmark_node(self, node):
        if not isinstance(node, dict):
            return
        self._last_bookmark_node_id = node.get('id')
        if self._is_group_separator_node(node):
            _mw.show_toast(self, tr("提示"), tr("该分组为分隔标记，不打开路径"), level="info")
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
            elif _mw._tab_target_available(local_path):
                self.add_new_tab(local_path, target_tabwidget=target_tw,
                                 bookmark_group_color=group_color, bookmark_source_node_id=bookmark_node_id)
            else:
                _mw.show_toast(self, tr("路径错误"), tr("路径不存在: {}").format(local_path), level="warning")
        elif url.startswith('shell:'):
            # shell:OneDrive 解析为真实路径（避免Shell.Explorer无法正确显示内容）
            if url.lower() == 'shell:onedrive':
                onedrive_path = os.environ.get('OneDrive', '')
                if onedrive_path and os.path.exists(onedrive_path):
                    self.add_new_tab(onedrive_path, target_tabwidget=target_tw,
                                     bookmark_group_color=group_color, bookmark_source_node_id=bookmark_node_id)
                else:
                    _mw.show_toast(self, tr("路径错误"), tr("未找到 OneDrive 文件夹"), level="warning")
            else:
                self.add_new_tab(url, is_shell=True, target_tabwidget=target_tw,
                                 bookmark_group_color=group_color, bookmark_source_node_id=bookmark_node_id)
        elif os.path.isabs(url) and _mw._tab_target_available(url):
            self.add_new_tab(url, target_tabwidget=target_tw,
                             bookmark_group_color=group_color, bookmark_source_node_id=bookmark_node_id)
        else:
            _mw.show_toast(self, tr("不支持的书签"), tr("暂不支持打开此类型书签: {}").format(url), level="warning")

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

        from .commands import add_command_action
        if is_group_separator:
            add_command_action(self, menu, 'rename_bookmark_group', bookmark_id)
            label = tr('展开分组') if node.get('group_collapsed', False) else tr('折叠分组')
            add_command_action(self, menu, 'toggle_bookmark_group', bookmark_id, label=label)
            add_command_action(self, menu, 'close_bookmark_group_tabs', bookmark_id)
            add_command_action(self, menu, 'keep_bookmark_group_tabs', bookmark_id)
            menu.addSeparator()
        add_command_action(self, menu, 'delete_bookmark', bookmark_id, bookmark_name)
        
        debug_print(f"[DEBUG] Showing menu...")
        _mw.exec_menu(menu, pos)
        debug_print(f"[DEBUG] Menu closed")

    def confirm_delete_bookmark(self, bookmark_id, bookmark_name):
        """直接删除书签并给出轻量提示"""
        self.delete_bookmark_by_id(bookmark_id)
        _mw.show_toast(self, tr("已删除"), tr("书签 '{}' 已删除").format(bookmark_name), level="info")

    def populate_bookmark_bar_menu(self):
        from .commands import bind_command_action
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
            bind_command_action(self, action, 'open_bookmark', node)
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
        
        _mw.show_toast(
            self,
            tr("设置已更新"),
            tr("Explorer窗口监听已{}\n{}").format('启用' if checked else '禁用', '新打开的文件管理器窗口将自动嵌入到标签页中' if checked else '新打开的文件管理器窗口将独立显示'),
            level="info",
        )

    def show_bookmark_manager_dialog(self):
        self.bookmark_manager_dialog = BookmarkManagerDialog(self.bookmark_manager, self)
        self.bookmark_manager_dialog.exec_()
        self.bookmark_manager_dialog = None
