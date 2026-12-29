"""标签分组与书签分组：分组配色、拖放插入、跨分屏移动标签组。

由 MainWindow 继承；从 mainwindow.py 拆出，行为不变。"""

import os

from PyQt5.QtCore import Qt
from PyQt5.QtGui import QIcon
from PyQt5.QtWidgets import QInputDialog, QWidget

from ._mainwindow_ref import mainwindow_module as _mw
from .debuglog import debug_print
from .i18n import tr
from .tabbar import tab_is_available
from .widgets import _pinned_tab_icon


class TabGroupsMixin:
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
            _mw.show_toast(self, tr("提示"), tr("请先选择一个标签页后再插入分组"), level="warning")
            return False

        cur = tw.currentIndex()
        if cur < 0 or cur >= cs.count():
            debug_print(f"[TabGroup] Insert failed: invalid current index={cur}, tab_count={cs.count()}")
            _mw.show_toast(self, tr("提示"), tr("请先选择一个标签页后再插入分组"), level="warning")
            return False

        current_tab = cs.widget(cur)
        if current_tab is None:
            _mw.show_toast(self, tr("提示"), tr("请先选择一个标签页后再插入分组"), level="warning")
            return False
        if bool(getattr(current_tab, 'is_pinned', False)):
            debug_print(f"[TabGroup] Insert skipped: current pinned index={cur}")
            _mw.show_toast(self, tr("提示"), tr("固定标签不参与分组"), level="warning")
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
            _mw.show_toast(self, tr("分组已取消"), tr("当前标签已取消分组"), level="info")
        else:
            debug_print(
                f"[TabGroup] Created group: pane={'right' if tw is getattr(self, 'split_tab_widget', None) else 'left'}, "
                f"current={cur}, color={color}"
            )
            _mw.show_toast(self, tr("分组已插入"), tr("当前标签及其左侧已创建分组"), level="info")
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
        _mw.show_toast(self, tr("分组已重命名"), tr("已重命名为：{}").format(new_name), level="info")
        return True

    def toggle_group_collapsed(self, bookmark_id):
        children, idx, node = self._find_top_level_bookmark_info(bookmark_id)
        if node is None or not self._is_group_separator_node(node):
            return False
        collapsed = bool(node.get('group_collapsed', False))
        node['group_collapsed'] = not collapsed
        self.bookmark_manager.save_bookmarks()
        self.populate_bookmark_bar_menu()
        _mw.show_toast(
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
            _mw.show_toast(self, tr("提示"), tr("没有已打开的该分组标签页"), level="info")
            return False

        closed = self._close_tabs_matching_group_color(group_color, invert=False)
        if closed <= 0:
            _mw.show_toast(self, tr("提示"), tr("没有已打开的该分组标签页"), level="info")
            return False

        _mw.show_toast(self, tr("已关闭分组标签页"), tr("已关闭 {} 个标签页").format(closed), level="info")
        return True

    def keep_only_current_group_tabs(self, bookmark_id):
        children, idx, node = self._find_top_level_bookmark_info(bookmark_id)
        if node is None or not self._is_group_separator_node(node):
            return False
        group_color = str(node.get('group_color', '') or '').strip().lower()
        if not group_color:
            _mw.show_toast(self, tr("提示"), tr("没有已打开的该分组标签页"), level="info")
            return False
        closed = self._close_tabs_matching_group_color(group_color, invert=True)
        _mw.show_toast(self, tr("已保留当前分组"), tr("已关闭其它分组 {} 个标签页").format(closed), level="info")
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
            _mw._remove_tab_and_page(tw, i)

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
            _mw.show_toast(self, tr("拖拽标签"), tr("左侧至少需要保留一个标签页。"), level="warning", duration=2000)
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
            _mw._remove_tab_and_page(src_tw, i)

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
            _mw.show_toast(self, tr("拖拽标签"), tr("左侧至少需要保留一个标签页。"), level="warning", duration=2000)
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
        _mw._remove_tab_and_page(src_tw, src_index)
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
