"""标签栏与拖放标签控件。"""

import os
from time import monotonic

from PyQt5.QtCore import QEasingCurve, QEvent, QPoint, QRect, QSize, Qt, QTimer, QVariantAnimation, pyqtSignal
from PyQt5.QtGui import QCursor, QDragEnterEvent, QDropEvent
from PyQt5.QtWidgets import (
    QMenuBar, QTabBar, QTabWidget, QToolButton, QStyle, QStyleOptionTab, QStylePainter, QToolTip,
)

from . import theme as _theme
from .i18n import tr
from .debuglog import debug_print
from .native_titlebar import start_native_window_drag
from .widgets import _set_tool_icon
from .bookmarks import is_builtin_bookmark


_TAB_WHEEL_INTERVAL_SECONDS = 0.1


class DragDropTabWidget(QTabWidget):
    """支持拖放文件夹的自定义QTabWidget"""
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.main_window = parent
        self._win_drag_origin = None
        self.currentChanged.connect(self._refresh_close_button)

    def _refresh_close_button(self, idx):
        tabbar = self.tabBar()
        if hasattr(tabbar, 'show_close_button_under_cursor'):
            tabbar.show_close_button_under_cursor()

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            tabbar = self.tabBar()
            if event.pos().y() < tabbar.height():
                tabbar_pos = tabbar.mapFrom(self, event.pos())
                if not tabbar.rect().contains(tabbar_pos) or tabbar.tabAt(tabbar_pos) == -1:
                    self._win_drag_origin = event.globalPos()
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if self._win_drag_origin is not None and (event.buttons() & Qt.LeftButton):
            from PyQt5.QtWidgets import QApplication
            if (event.globalPos() - self._win_drag_origin).manhattanLength() >= QApplication.startDragDistance():
                self._win_drag_origin = None
                start_native_window_drag(self)
                event.accept()
                return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        self._win_drag_origin = None
        super().mouseReleaseEvent(event)

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()
    
    def dragMoveEvent(self, event):
        """允许在整个 TabWidget 区域内拖动"""
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()
    
    def mouseDoubleClickEvent(self, event):
        """捕获 TabWidget 区域的双击事件"""
        from PyQt5.QtCore import QPoint
        # 获取 TabBar 的几何位置
        tabbar = self.tabBar()
        # 将事件位置转换为 TabBar 的坐标系
        tabbar_pos = tabbar.mapFrom(self, event.pos())
        
        debug_print(f"[DEBUG] TabWidget double click: pos={event.pos()}, tabbar_pos={tabbar_pos}")
        debug_print(f"[DEBUG] TabBar rect: {tabbar.rect()}")
        
        # 检查点击是否在 TabBar 的矩形范围内（使用 TabBar 自己的坐标系）
        in_tabbar = tabbar.rect().contains(tabbar_pos)
        debug_print(f"[DEBUG] In TabBar: {in_tabbar}")
        
        if in_tabbar:
            # 在 TabBar 内，检查是否点击在空白区域
            clicked_tab = tabbar.tabAt(tabbar_pos)
            debug_print(f"[DEBUG] Clicked tab index: {clicked_tab}")
            
            if clicked_tab == -1:
                # 空白区域，打开新标签页（归属本标签组，左右分屏各自独立）
                if self.main_window and hasattr(self.main_window, 'add_new_tab'):
                    debug_print(f"[DEBUG] Opening new tab from TabBar blank area...")
                    self.main_window.add_new_tab(target_tabwidget=self)
                    return
        else:
            # 不在 TabBar 内，检查是否在标签页头部区域（TabBar 右侧的空白）
            # 获取 TabWidget 的 TabBar 所在的区域高度
            if event.pos().y() < tabbar.height():
                debug_print(f"[DEBUG] Click is in tab header area but outside TabBar")
                # 这是标签头和按钮之间的空白区域，打开新标签页（归属本标签组）
                if self.main_window and hasattr(self.main_window, 'add_new_tab'):
                    debug_print(f"[DEBUG] Opening new tab from header blank area...")
                    self.main_window.add_new_tab(target_tabwidget=self)
                    return
        
        super().mouseDoubleClickEvent(event)

    def dropEvent(self, event: QDropEvent):
        if event.mimeData().hasUrls():
            urls = event.mimeData().urls()
            
            # 获取拖拽位置
            drop_pos = event.pos()
            tabbar = self.tabBar()
            tabbar_pos = tabbar.mapFrom(self, drop_pos)
            
            in_tabbar_area = tabbar.rect().contains(tabbar_pos)
            target_index = tabbar.tabAt(tabbar_pos) if in_tabbar_area else -1
            stack = (self.main_window._content_stack_for(self)
                     if target_index >= 0 and self.main_window
                     and hasattr(self.main_window, '_content_stack_for') else None)
            target = stack.widget(target_index) if stack is not None and target_index < stack.count() else None
            group_color = _tab_group_color(target)
            group_name = str(getattr(target, 'tab_group_name', '') or '') if group_color else ''
            group_collapsed = bool(getattr(target, 'tab_group_collapsed', False)) if group_color else False
            insert_index = target_index + 1
            
            debug_print(f"[DEBUG] Drop event: pos={drop_pos}, in_tabbar_area={in_tabbar_area}")
            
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
                    debug_print(f"[DEBUG] Processing dropped path: {path}")
                    if os.path.isdir(path):
                        folder = path
                    elif os.path.isfile(path):
                        folder = os.path.dirname(path)
                    else:
                        continue
                    if folder and self.main_window and hasattr(self.main_window, 'add_new_tab'):
                        if group_color:
                            new_index = self.main_window.add_new_tab(
                                folder, target_tabwidget=self, bookmark_group_color=group_color,
                                tab_group_name=group_name, tab_group_collapsed=group_collapsed)
                            if new_index >= 0:
                                if new_index != insert_index:
                                    tabbar.moveTab(new_index, insert_index)
                                    self.main_window._schedule_session_snapshot()
                                insert_index += 1
                        else:
                            self.main_window.add_new_tab(folder, target_tabwidget=self)
            event.acceptProposedAction()
        else:
            event.ignore()


def _tab_group_color(pane):
    if pane is None or bool(getattr(pane, 'is_pinned', False)):
        return ''
    return str(getattr(pane, 'bookmark_group_color', '') or '').strip()


def tab_group_runs(panes):
    """返回 [(起始索引, 结束索引, 颜色)]：连续同色的非固定标签构成一个分组。"""
    runs, index = [], 0
    while index < len(panes):
        color = _tab_group_color(panes[index])
        if not color:
            index += 1
            continue
        end = index
        while end + 1 < len(panes) and _tab_group_color(panes[end + 1]) == color:
            end += 1
        runs.append((index, end, color))
        index = end + 1
    return runs


def tab_is_available(bar, index):
    """Navigation uses the target visibility while collapsing tabs still occupy space."""
    return getattr(bar, '_group_target_visibility', {}).get(index, bar.isTabVisible(index))


class _GroupChip(QToolButton):
    """分组首个标签左侧的极简胶囊徽章；点击折叠/展开分组。"""

    def set_group(self, text, color, tooltip, has_name):
        self.has_group_name = has_name
        background, foreground = _theme.group_chip_colors(color)
        pad_h = 6 if has_name else 4
        style = (f"QToolButton {{ background: {background}; color: {foreground}; border: none;"
                 f" border-radius: 5px; padding: 1px {pad_h}px; font-size: 8pt; font-weight: 600; }}"
                 f"QToolButton:hover {{ opacity: 0.9; }}")
        if self.styleSheet() != style:
            self.setStyleSheet(style)
        self.setText(text)
        self.setAccessibleName(text)
        self.setToolTip(tooltip)
        self.adjustSize()


# 自定义MenuBar以支持右键菜单
class CustomMenuBar(QMenuBar):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.main_window = parent
        self._action_group_colors = {}
        self._win_drag_origin = None

    def set_action_group_colors(self, action_colors):
        self._action_group_colors = dict(action_colors or {})
        self.update()
    
    def mousePressEvent(self, event):
        """处理菜单栏的鼠标点击（右键书签菜单；空白区左键拖拽移动主窗口）。"""
        if event.button() == Qt.LeftButton and self.actionAt(event.pos()) is None:
            self._win_drag_origin = event.globalPos()
        else:
            self._win_drag_origin = None
        if event.button() == Qt.RightButton:
            pos = event.pos()
            action = self.actionAt(pos)
            
            debug_print(f"[DEBUG] CustomMenuBar right click at {pos}, action: {action}")
            
            if action and self.main_window:
                if hasattr(self.main_window, 'bookmark_actions') and action in self.main_window.bookmark_actions:
                    node = self.main_window.bookmark_actions[action]
                    bookmark_id = node.get('id')
                    bookmark_name = node.get('name', '')
                    
                    debug_print(f"[DEBUG] Found bookmark: {bookmark_name} (ID: {bookmark_id})")
                    
                    if not is_builtin_bookmark(node):
                        global_pos = self.mapToGlobal(pos)
                        debug_print(f"[DEBUG] Showing context menu at: {global_pos}")
                        self.main_window.show_bookmark_context_menu(global_pos, bookmark_id, bookmark_name)
                        event.accept()
                        return
                else:
                    debug_print(f"[DEBUG] No bookmark action found")
        
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if self._win_drag_origin is not None and (event.buttons() & Qt.LeftButton):
            from PyQt5.QtWidgets import QApplication
            if (event.globalPos() - self._win_drag_origin).manhattanLength() >= QApplication.startDragDistance():
                self._win_drag_origin = None
                start_native_window_drag(self)
                event.accept()
                return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        self._win_drag_origin = None
        super().mouseReleaseEvent(event)

    def paintEvent(self, event):
        super().paintEvent(event)
        if not self._action_group_colors:
            return
        try:
            from PyQt5.QtCore import QRectF
            from PyQt5.QtGui import QPainter, QColor, QPainterPath
            painter = QPainter(self)
            painter.setRenderHint(QPainter.Antialiasing, True)
            painter.setPen(Qt.NoPen)
            for action in self.actions():
                color_hex = self._action_group_colors.get(action)
                if not color_hex:
                    continue
                rect = self.actionGeometry(action)
                if not rect.isValid() or rect.width() <= 14:
                    continue
                inset = min(10.0, rect.width() * 0.18)
                pill = QRectF(rect.left() + inset, rect.bottom() - 2.5,
                              max(6.0, rect.width() - 2.0 * inset), 2.2)
                path = QPainterPath()
                path.addRoundedRect(pill, 1.1, 1.1)
                painter.fillPath(path, QColor(color_hex))
            painter.end()
        except Exception:
            pass


def _tab_display_labels(paths):
    """标签标题仅显示路径最后一级名称（特殊目录显示中文名，盘符根保留如 D:\\），完整路径见悬停提示。"""
    from pathlib import PureWindowsPath
    special = {'shell:RecycleBinFolder': tr('回收站'), 'shell:MyComputerFolder': tr('此电脑'),
               'shell:Desktop': tr('桌面'), 'shell:NetworkPlacesFolder': tr('网络')}
    labels = []
    for path in paths:
        label = special.get(path)
        if label is None:
            raw = str(path or '').strip()
            if not raw:
                label = tr('新标签页')
            else:
                parts = PureWindowsPath(raw).parts
                label = str(parts[-1]) if parts else raw
        labels.append(label)
    return labels


class CustomTabBar(QTabBar):
    rowsHeightChanged = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self._multi_row = False
        self._row_rects = []
        self._row_height = 0
        self._layout_pending = False
        self.main_window = None
        self.owner_tabwidget = None  # 所属标签组的 QTabWidget（左侧或右侧分屏组）
        self.hovered_tab = -1  # 当前鼠标悬停的标签页索引
        self.setMouseTracking(True)  # 启用鼠标追踪
        self.setAttribute(Qt.WA_Hover, True)
        # 自行处理拖拽（组内重排 + 跨组转移），不用原生 setMovable：
        # 原生拖拽会把被拖标签夹在标签栏自身右边缘，拖出本栏时“卡在右侧看不到”，
        # 且无法给跨组拖拽提供清晰的落点预览。手动实现可全程显示跟随光标的浮动预览。
        self.setMovable(False)
        # 连接标签移动信号（手动 moveTab 仍会触发 tabMoved → on_tab_moved 同步内容栈）
        self.tabMoved.connect(self.on_tab_moved)
        self.currentChanged.connect(self._sync_close_icons)
        # 拖拽期间抑制重型 on_tab_changed 操作
        self._is_dragging_tab = False
        # 拖拽状态：内容面板(对象身份)、标题、起始索引、按下位置、是否已进入拖拽、浮动预览
        self._press_content = None
        self._press_title = ""
        self._press_index = -1
        self._press_pos = None
        self._drag_button = None
        self._press_group_block = None
        self._dragging = False
        self._drag_preview = None
        self._suppress_context_menu_once = False
        self._drop_indicator_active = False
        self._drop_indicator_index = -1
        self._wheel_remainder = 0
        self._last_wheel_switch = None
        self._group_widths = {}
        self._group_target_visibility = {}
        self._group_animation = QVariantAnimation(self)
        self._group_animation.setDuration(500)
        self._group_animation.setEasingCurve(QEasingCurve.InOutCubic)
        self._group_animation.valueChanged.connect(self._animate_group_widths)
        self._group_animation.finished.connect(self._finish_group_animation)
        from PyQt5.QtCore import QTimer
        self._drag_end_timer = QTimer(self)
        self._drag_end_timer.setSingleShot(True)
        self._drag_end_timer.setInterval(150)
        self._drag_end_timer.timeout.connect(self._on_drag_end_timeout)

    def set_multi_row(self, enabled):
        enabled = bool(enabled)
        if self._multi_row == enabled:
            return
        self._multi_row = enabled
        owner = self._owner_tw()
        if owner is not None:
            if enabled:
                owner.installEventFilter(self)
            else:
                owner.removeEventFilter(self)
        self.setUsesScrollButtons(not enabled)
        self.setMinimumHeight(0)
        self.setMaximumHeight(16777215)
        self._schedule_row_layout()

    def _schedule_row_layout(self):
        if not self._layout_pending:
            self._layout_pending = True
            QTimer.singleShot(0, self._update_row_layout)

    def _update_row_layout(self):
        self._layout_pending = False
        if not self._multi_row:
            self._row_rects = []
            self._row_height = 0
            self.updateGeometry()
            self.rowsHeightChanged.emit()
            self.update()
            return
        owner = self._owner_tw()
        width = max(1, owner.width() if owner is not None else self.width())
        sizes = [self.tabSizeHint(i) for i in range(self.count())]
        height = max([size.height() for size in sizes] or [super().sizeHint().height(), 1])
        rects = []
        x = y = 0
        for index, size in enumerate(sizes):
            if not self.isTabVisible(index):
                rects.append(QRect())
                continue
            tab_width = min(width, max(1, size.width()))
            if x and x + tab_width > width:
                x = 0
                y += height
            rects.append(QRect(x, y, tab_width, height))
            x += tab_width
        row_height = y + height
        changed = row_height != self._row_height
        self._row_rects = rects
        self._row_height = row_height
        self.setFixedHeight(row_height)
        self._position_row_buttons()
        self.updateGeometry()
        self.update()
        if changed:
            self.rowsHeightChanged.emit()

    def _position_row_buttons(self):
        for index, rect in enumerate(self._row_rects):
            for side in (QTabBar.LeftSide, QTabBar.RightSide):
                button = self.tabButton(index, side)
                if button is None:
                    continue
                if not rect.isValid():
                    button.hide()
                    continue
                size = button.sizeHint().expandedTo(button.minimumSizeHint()).boundedTo(button.maximumSize())
                size = size.boundedTo(rect.size())
                x = rect.left() + 6 if side == QTabBar.LeftSide else rect.right() - size.width() - 5
                y = rect.center().y() - size.height() // 2
                if isinstance(button, _GroupChip):
                    scale = float(getattr(self.main_window, 'dpi_scale', 1.0) or 1.0)
                    y = min(y + int(2 * scale), rect.bottom() - size.height() + 1)
                    if index == self.currentIndex():
                        y = self._selected_chip_y(rect, y, size.height())
                button.setGeometry(x, y, size.width(), size.height())
                button.show()

    def _selected_chip_y(self, rect, y, height):
        scale = float(getattr(self.main_window, 'dpi_scale', 1.0) or 1.0)
        border = max(2, round(3 * scale))
        top = rect.top() + int(4 * scale) + border
        bottom = rect.bottom() - border
        if height > bottom - top + 1:
            return y
        return max(top, min(y, bottom - height + 1))

    def tabRect(self, index):
        if self._multi_row:
            if 0 <= index < len(self._row_rects):
                return QRect(self._row_rects[index])
            return QRect()
        return super().tabRect(index)

    def tabAt(self, pos):
        if self._multi_row:
            return next((i for i, rect in enumerate(self._row_rects) if rect.contains(pos)), -1)
        return super().tabAt(pos)

    def row_insert_index(self, pos):
        visible = [(i, rect) for i, rect in enumerate(self._row_rects) if rect.isValid()]
        if not visible:
            return 0
        rows = {}
        for index, rect in visible:
            rows.setdefault(rect.top(), []).append((index, rect))
        top = min(rows, key=lambda y: max(y - pos.y(), pos.y() - rows[y][0][1].bottom(), 0))
        row = rows[top]
        for index, rect in row:
            if pos.x() < rect.center().x():
                return index
        return row[-1][0] + 1

    def sizeHint(self):
        size = super().sizeHint()
        if self._multi_row:
            owner = self._owner_tw()
            return QSize(owner.width() if owner is not None else size.width(),
                         self._row_height or size.height())
        return size

    def minimumSizeHint(self):
        size = super().minimumSizeHint()
        if self._multi_row:
            size.setWidth(0)
        return size

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if self._multi_row:
            self._schedule_row_layout()

    def eventFilter(self, watched, event):
        if self._multi_row and watched is self._owner_tw() and event.type() == QEvent.Resize:
            self._schedule_row_layout()
        return super().eventFilter(watched, event)

    def tabSizeHint(self, index):
        size = super().tabSizeHint(index)
        if index in self._group_widths:
            size.setWidth(self._group_widths[index])
        else:
            scale = float(getattr(self.main_window, 'dpi_scale', 1.0) or 1.0)
            width = max(1, round(120 * scale))
            chip = self.tabButton(index, QTabBar.LeftSide)
            if isinstance(chip, _GroupChip):
                text_width = self.fontMetrics().horizontalAdvance(self.tabText(index))
                width = max(width, size.width() - text_width + round(40 * scale))
            size.setWidth(width)
        return size

    def minimumTabSizeHint(self, index):
        return self.tabSizeHint(index)

    def animate_group_change(self, change):
        # QTabWidget resets expanding when installing its bar; disable it here
        # so freed space cannot stretch the leader and cause a final snap.
        self.setExpanding(False)
        before = [self.tabRect(i).width() if self.isTabVisible(i) else 0
                  for i in range(self.count())]
        self._finish_group_animation()
        change()
        if not self.isVisible():
            return
        after = [self.tabRect(i).width() if self.isTabVisible(i) else 0 for i in range(self.count())]
        self._group_width_ranges = {i: (start, end) for i, (start, end) in enumerate(zip(before, after))
                                    if start != end}
        if not self._group_width_ranges:
            return
        self._group_target_visibility = {i: self.isTabVisible(i) for i in self._group_width_ranges}
        self._group_widths = {i: max(1, start) for i, (start, _end) in self._group_width_ranges.items()}
        for i in self._group_widths:
            self.setTabVisible(i, True)
        self._animate_group_widths(0.0)
        self._group_animation.setStartValue(0.0)
        self._group_animation.setEndValue(1.0)
        self._group_animation.start()

    def _animate_group_widths(self, progress):
        for index, (start, end) in self._group_width_ranges.items():
            self._group_widths[index] = max(1, round(start + (end - start) * progress))
        if self._group_widths:
            # Reinstalling a button invalidates Qt's cached tab size hints.
            index = next(iter(self._group_widths))
            self.setTabButton(index, QTabBar.RightSide, self.tabButton(index, QTabBar.RightSide))
            for index in self._group_widths:
                button = self.tabButton(index, QTabBar.RightSide)
                if button is not None:
                    button.hide()
        self.updateGeometry()
        self.update()
        if self._multi_row:
            self._schedule_row_layout()

    def _finish_group_animation(self, apply_visibility=True):
        self._group_animation.stop()
        visibility = self._group_target_visibility
        had_widths = bool(self._group_widths)
        self._group_target_visibility = {}
        self._group_widths = {}
        for index, visible in visibility.items():
            if apply_visibility and index < self.count():
                self.setTabVisible(index, visible)
        if had_widths:
            for index in range(self.count()):
                button = self.tabButton(index, QTabBar.RightSide)
                self.setTabButton(index, QTabBar.RightSide, button)
                if button is not None:
                    button.setVisible(self.isTabVisible(index))
        self.updateGeometry()
        self.update()
        if self._multi_row:
            self._schedule_row_layout()

    def _paint_tab_separators(self):
        """极简呼吸分隔：只在两个都未选中、未悬停的相邻标签之间画一条柔和短竖线。"""
        from PyQt5.QtGui import QPainter, QColor
        current, hovered = self.currentIndex(), self.tabAt(self.mapFromGlobal(QCursor.pos()))
        if not self.underMouse():
            hovered = -1
        visible = [i for i in range(self.count()) if self.isTabVisible(i) and self.tabRect(i).width() > 4]
        painter = QPainter(self)
        if not self._multi_row:
            painter.setClipRect(self._single_row_clip_rect())
        color = QColor(_theme.qcolor('tab-separator'))
        if color.isValid():
            color.setAlpha(min(color.alpha(), 110))
        mw = getattr(self, 'main_window', None)
        cs = mw._content_stack_for(self._owner_tw()) if mw is not None and hasattr(mw, '_content_stack_for') else None
        for left, right in zip(visible, visible[1:]):
            if self.tabRect(left).top() != self.tabRect(right).top():
                continue
            if {left, right} & {current, hovered}:
                continue
            # 同分组相邻标签不画硬竖线，让同组视觉自然连成一体
            if cs is not None and left < cs.count() and right < cs.count():
                lc = _tab_group_color(cs.widget(left))
                rc = _tab_group_color(cs.widget(right))
                if lc and lc == rc:
                    continue
            rect = self.tabRect(left)
            inset = max(7, int(rect.height() * 0.28))
            painter.fillRect(rect.right(), rect.top() + inset, 1, max(4, rect.height() - 2 * inset), color)
        painter.end()

    def _paint_tab_label(self, painter, index, option, rect):
        """靠左绘制标签图标与文字，修复 Qt QTabBar 忽略 QSS text-align: left 导致文字居中的问题。"""
        from PyQt5.QtGui import QColor, QFont, QIcon
        scale = float(getattr(getattr(self, 'main_window', None), 'dpi_scale', 1.0) or 1.0)
        is_selected = (index == self.currentIndex())
        is_hovered = (index == self.hovered_tab)
        active_pane = self.property('activePane') is not False

        margin_top = int(4 * scale)
        pad_l = max(8, int(round(10 * scale)))
        pad_r = max(6, int(round(8 * scale)))
        body_top = rect.top() + margin_top
        body_bottom = rect.bottom()
        body_h = max(1, body_bottom - body_top + 1)

        left = rect.left() + pad_l
        left_btn = self.tabButton(index, QTabBar.LeftSide)
        if left_btn is not None and left_btn.isVisible():
            left = max(left, left_btn.geometry().right() + max(4, int(round(5 * scale))))

        right = rect.right() - pad_r
        right_btn = self.tabButton(index, QTabBar.RightSide)
        if right_btn is not None and right_btn.isVisible():
            eff = getattr(right_btn, '_close_opacity', None)
            btn_shown = True if eff is None else (eff.opacity() > 0.05)
            if btn_shown:
                right = min(right, right_btn.geometry().left() - max(3, int(round(4 * scale))))

        painter.save()
        if not option.icon.isNull():
            icon_sz = option.iconSize
            iw = icon_sz.width() if icon_sz.isValid() and icon_sz.width() > 0 else max(14, int(round(16 * scale)))
            ih = icon_sz.height() if icon_sz.isValid() and icon_sz.height() > 0 else iw
            ih = min(ih, body_h)
            iw = min(iw, max(1, right - left))
            iy = body_top + (body_h - ih) // 2
            mode = QIcon.Normal if self.isTabEnabled(index) else QIcon.Disabled
            option.icon.paint(painter, QRect(left, iy, iw, ih), Qt.AlignCenter, mode)
            left += iw + max(4, int(round(4 * scale)))

        avail_w = right - left
        if avail_w > 2:
            font = QFont(self.font())
            if is_selected and active_pane:
                font.setWeight(QFont.DemiBold)
            painter.setFont(font)

            custom_color = self.tabTextColor(index)
            if isinstance(custom_color, QColor) and custom_color.isValid():
                fg = custom_color
            elif is_selected:
                fg = _theme.qcolor('tab-selected-fg' if active_pane else 'tab-unfocused-active-fg')
            elif is_hovered:
                fg = _theme.qcolor('fg')
            else:
                fg = _theme.qcolor('tab-inactive-fg')
            painter.setPen(fg)

            raw_text = self.tabText(index)
            elide = self.elideMode()
            if elide == Qt.ElideNone:
                elide = Qt.ElideRight
            shown = painter.fontMetrics().elidedText(raw_text, elide, avail_w)
            painter.drawText(
                QRect(left, body_top, avail_w, body_h),
                Qt.AlignLeft | Qt.AlignVCenter | Qt.TextSingleLine,
                shown,
            )
        painter.restore()

    def _single_row_clip_rect(self):
        """单行模式存在左右滚动箭头按钮时，裁掉按钮覆盖区避免标签文字穿透。"""
        tab_btns = set()
        for idx in range(self.count()):
            for side in (QTabBar.LeftSide, QTabBar.RightSide):
                btn = self.tabButton(idx, side)
                if btn is not None:
                    tab_btns.add(btn)
        clip_right = self.width()
        for child in self.findChildren(QToolButton):
            if child in tab_btns or child.parentWidget() is not self or not child.isVisible():
                continue
            if child.geometry().left() > self.width() // 2:
                clip_right = min(clip_right, child.geometry().left())
        return QRect(0, 0, max(0, clip_right), self.height())

    def _paint_chrome_active_tab(self, painter, rect, active_pane):
        """Chrome 式高辨识无缝活动标签：
        1) 柔和侧肩微影使活动纸页自然浮出；
        2) 顶部 8px 圆角 + 底部 6px 外扩微弧倒角，底边零分割线融进正下方地址栏；
        3) 顶部与两侧 1px 清晰轮廓微光（底部敞开），暗色/亮色屏下皆轮廓分明；
        4) 仅活动标签独占顶部 3px 柔光焦点色条 + 极柔顶部光晕（与底部标签分组色轨完全正交）。"""
        from PyQt5.QtCore import QRectF
        from PyQt5.QtGui import QColor, QLinearGradient, QPainter, QPainterPath, QPen
        scale = float(getattr(getattr(self, 'main_window', None), 'dpi_scale', 1.0) or 1.0)
        top_r = max(6.0, 8.0 * scale)
        foot_r = max(4.0, 6.0 * scale)
        top = float(rect.top() + int(3 * scale))
        bottom = float(self.height())
        left = float(rect.left()) + 1.0
        right = float(rect.right())
        if right - left < top_r * 2 + 2:
            return False

        fill = _theme.qcolor('toolbar-surface-bg' if active_pane else 'tab-active-bg')
        path = QPainterPath()
        path.moveTo(left - foot_r, bottom)
        path.quadTo(left, bottom, left, bottom - foot_r)
        path.lineTo(left, top + top_r)
        path.quadTo(left, top, left + top_r, top)
        path.lineTo(right - top_r, top)
        path.quadTo(right, top, right, top + top_r)
        path.lineTo(right, bottom - foot_r)
        path.quadTo(right, bottom, right + foot_r, bottom)
        path.closeSubpath()

        painter.save()
        painter.setRenderHint(QPainter.Antialiasing, True)

        # 1) 轻盈侧肩阴影，增强前后景深
        shadow = QColor(0, 0, 0, 58 if _theme.is_dark() else 22)
        shadow_path = QPainterPath()
        shadow_path.moveTo(left - 1.0, bottom)
        shadow_path.lineTo(left - 1.0, top + top_r)
        shadow_path.quadTo(left - 1.0, top - 1.0, left + top_r, top - 1.0)
        shadow_path.lineTo(right - top_r, top - 1.0)
        shadow_path.quadTo(right + 1.0, top - 1.0, right + 1.0, top + top_r)
        shadow_path.lineTo(right + 1.0, bottom)
        painter.setPen(QPen(shadow, 2.0))
        painter.setBrush(Qt.NoBrush)
        painter.drawPath(shadow_path)

        # 2) 主体抬升纸页填充（底边无缝直连地址栏）
        painter.setPen(Qt.NoPen)
        painter.setBrush(fill)
        painter.drawPath(path)

        # 3) 仅活动侧的当前标签绘制柔和顶部光晕 + 独占 3px 主题焦点指示条
        if active_pane:
            accent = _theme.qcolor('tab-selected-accent')
            if not accent.isValid():
                accent = _theme.qcolor('focus-border')
            if accent.isValid():
                painter.save()
                painter.setClipPath(path)
                # 顶部微光渐变向下自然衰减 14px，显著拉开与非活动标签的视觉权重
                glow_h = max(12.0, 14.0 * scale)
                grad = QLinearGradient(left, top, left, top + glow_h)
                top_glow = QColor(accent)
                top_glow.setAlpha(46 if _theme.is_dark() else 28)
                end_glow = QColor(accent)
                end_glow.setAlpha(0)
                grad.setColorAt(0.0, top_glow)
                grad.setColorAt(1.0, end_glow)
                painter.fillRect(QRectF(left, top, right - left, glow_h), grad)

                # 顶部 3px 圆角焦点条（只属于当前选中页，永不与底部分组色轨冲突）
                bar_h = max(2.6, 3.0 * scale)
                bar_inset = max(4.0, top_r * 0.55)
                bar_w = max(8.0, (right - left) - bar_inset * 2.0)
                bar_rect = QRectF(left + bar_inset, top + 0.5, bar_w, bar_h)
                bar_path = QPainterPath()
                bar_path.addRoundedRect(bar_rect, bar_h / 2.0, bar_h / 2.0)
                painter.fillPath(bar_path, accent)
                painter.restore()

        # 4) 顶部与两侧 1px 清晰高光描边（底部不封口，保持与地址栏连体无缝）
        rim = _theme.qcolor('tab-selected-border' if active_pane else 'chrome-border')
        if rim.isValid():
            outline = QPainterPath()
            outline.moveTo(left + 0.5, bottom)
            outline.lineTo(left + 0.5, top + top_r)
            outline.quadTo(left + 0.5, top + 0.5, left + top_r, top + 0.5)
            outline.lineTo(right - top_r, top + 0.5)
            outline.quadTo(right - 0.5, top + 0.5, right - 0.5, top + top_r)
            outline.lineTo(right - 0.5, bottom)
            painter.setPen(QPen(rim, 1.0))
            painter.setBrush(Qt.NoBrush)
            painter.drawPath(outline)

        painter.restore()
        return True

    def paintEvent(self, event):
        if self._multi_row:
            self._position_row_buttons()
        else:
            index = self.currentIndex()
            chip = self.tabButton(index, QTabBar.LeftSide) if index >= 0 else None
            rect = self.tabRect(index) if chip is not None else QRect()
            if isinstance(chip, _GroupChip) and rect.isValid():
                y = self._selected_chip_y(rect, chip.y(), chip.height())
                if y != chip.y():
                    chip.move(chip.x(), y)

        painter = QStylePainter(self)
        if not self._multi_row:
            painter.setClipRect(self._single_row_clip_rect())
        current = self.currentIndex()
        active_pane = self.property('activePane') is not False
        order = [i for i in range(self.count()) if i != current]
        if 0 <= current < self.count():
            order.append(current)
        for index in order:
            if not self.isTabVisible(index):
                continue
            rect = self.tabRect(index)
            if not rect.isValid() or rect.width() <= 0:
                continue
            option = QStyleOptionTab()
            self.initStyleOption(option, index)
            option.rect = rect
            if self._multi_row:
                if index == self.hovered_tab:
                    option.state |= QStyle.State_MouseOver
                else:
                    option.state &= ~QStyle.State_MouseOver
            use_chrome_shape = (
                index == current and not self._multi_row
                and bool(self.property('chromeSeamlessTabs'))
            )
            if use_chrome_shape and self._paint_chrome_active_tab(painter, rect, active_pane):
                pass
            else:
                painter.drawControl(QStyle.CE_TabBarTabShape, option)
            self._paint_tab_label(painter, index, option, rect)
        painter.end()
        self._paint_tab_separators()
        try:
            mw = getattr(self, 'main_window', None)
            if mw is None:
                return
            show_markers = bool(getattr(mw, 'config', {}).get('show_tab_group_markers', True))
            if not show_markers:
                return
            cs = mw._content_stack_for(self._owner_tw()) if hasattr(mw, '_content_stack_for') else None
            if cs is None:
                return

            from PyQt5.QtCore import QPoint, QRectF
            from PyQt5.QtGui import QPainter, QColor, QPainterPath, QPen
            painter = QPainter(self)
            painter.setRenderHint(QPainter.Antialiasing, True)
            if not self._multi_row:
                painter.setClipRect(self._single_row_clip_rect())
            count = min(self.count(), cs.count())
            dpi_scale = float(getattr(mw, 'dpi_scale', 1.0) or 1.0)
            corner_radius = max(4.0, float(int(6 * dpi_scale)) - 0.5)
            rail_h = max(2.2, 2.5 * dpi_scale)
            panes = [cs.widget(i) for i in range(count)]
            for start, end, color_hex in tab_group_runs(panes):
                base = QColor(color_hex)
                if not base.isValid():
                    continue
                for i in range(start, end + 1):
                    rect = self.tabRect(i)
                    if not rect.isValid() or rect.width() <= 4:
                        continue
                    is_current = (i == self.currentIndex())
                    margin_top = int(4 * dpi_scale)
                    border = max(2, int(round(3 * dpi_scale)))

                    # 视觉通道正交：
                    # - 「当前选中」= 实体浮出卡片（无彩色顶线，纯亮底 + 1px 轮廓 + 底部直连内容区）；
                    # - 「标签分类」= 底部贯通彩色细轨（非活动成员）+ 组首胶囊 / 活动成员左侧圆角微竖标。
                    if not is_current:
                        raw_alpha = _theme.group_tab_fill_alpha(color_hex, False)
                        wash = QColor(base)
                        wash.setAlpha(max(8, round(raw_alpha * 0.13)))
                        inner = rect.adjusted(2, margin_top + 1, -2, -int(round(rail_h + 2)))
                        if inner.width() > 4 and inner.height() > 4:
                            wash_path = QPainterPath()
                            wash_path.addRoundedRect(QRectF(inner), corner_radius, corner_radius)
                            painter.fillPath(wash_path, wash)

                        left_inset = 6.0 * dpi_scale if i == start else 0.0
                        right_inset = 6.0 * dpi_scale if i == end else 0.0
                        rail_y = float(rect.bottom()) - rail_h + 0.5
                        rail_w = max(4.0, float(rect.width()) - left_inset - right_inset)
                        rail_rect = QRectF(float(rect.left()) + left_inset, rail_y, rail_w, rail_h)
                        rail_col = QColor(base)
                        rail_col.setAlpha(225)
                        rail_path = QPainterPath()
                        rail_path.addRoundedRect(rail_rect, rail_h / 2.0, rail_h / 2.0)
                        painter.fillPath(rail_path, rail_col)
                    else:
                        # 活动标签保持纯净实体浮出卡片（零顶线、绝不侵入文字区、不截断左右通透白边）：
                        # 仅在卡片内部轻染一层极柔同色底韵；若非组首（无左侧胶囊），在底缘齐平位置点缀一枚居中短色标呼应同组底轨。
                        raw_alpha = _theme.group_tab_fill_alpha(color_hex, True)
                        wash = QColor(base)
                        wash.setAlpha(max(8, round(raw_alpha * 0.10)))
                        inner = rect.adjusted(border, margin_top + border, -border, -border)
                        if inner.width() > 4 and inner.height() > 4:
                            wash_path = QPainterPath()
                            wash_path.addRoundedRect(QRectF(inner), corner_radius, corner_radius)
                            painter.fillPath(wash_path, wash)
                        chip = self.tabButton(i, QTabBar.LeftSide)
                        if not isinstance(chip, _GroupChip):
                            dash_w = max(14.0, min(28.0 * dpi_scale, float(rect.width()) * 0.28))
                            dash_x = float(rect.center().x()) - dash_w / 2.0
                            dash_y = float(rect.bottom()) - rail_h + 0.5
                            dash_col = QColor(base)
                            dash_col.setAlpha(245)
                            dash_path = QPainterPath()
                            dash_path.addRoundedRect(QRectF(dash_x, dash_y, dash_w, rail_h),
                                                     rail_h / 2.0, rail_h / 2.0)
                            painter.fillPath(dash_path, dash_col)

            # 拖拽时明确显示“将插入到这里”的位置指示线。
            if self._drop_indicator_active:
                insert_idx = int(self._drop_indicator_index)
                insert_idx = max(0, min(insert_idx, self.count()))
                x = 6
                indicator_rect = None
                if self.count() > 0:
                    if insert_idx >= self.count():
                        last_rect = self.tabRect(self.count() - 1)
                        if last_rect.isValid():
                            x = int(last_rect.right()) + 1
                            indicator_rect = last_rect
                    else:
                        target_rect = self.tabRect(insert_idx)
                        if target_rect.isValid():
                            x = int(target_rect.left())
                            indicator_rect = target_rect
                indicator = _theme.qcolor('focus-border')
                if not indicator.isValid():
                    indicator = QColor("#D32F2F")
                indicator.setAlpha(255)
                line_pen = QPen(indicator)
                line_pen.setWidth(4)
                painter.setPen(line_pen)
                y1 = (indicator_rect.top() + 8) if self._multi_row and indicator_rect else 8
                y2 = (indicator_rect.bottom() - 3) if self._multi_row and indicator_rect else self.height() - 3
                y2 = max(y1 + 10, y2)
                painter.drawLine(x, y1, x, y2)

                painter.setPen(Qt.NoPen)
                painter.setBrush(indicator)
                # 倒三角箭头，明确指示插入点
                painter.drawPolygon(
                    QPoint(x - 8, y1 - 7),
                    QPoint(x + 8, y1 - 7),
                    QPoint(x, y1)
                )
            painter.end()
        except Exception:
            pass

    def set_drop_insert_indicator(self, insert_index):
        try:
            idx = int(insert_index)
        except Exception:
            idx = -1
        idx = max(0, min(idx, self.count()))
        if self._drop_indicator_active and self._drop_indicator_index == idx:
            return
        self._drop_indicator_active = True
        self._drop_indicator_index = idx
        self.update()

    def clear_drop_insert_indicator(self):
        if not self._drop_indicator_active and self._drop_indicator_index < 0:
            return
        self._drop_indicator_active = False
        self._drop_indicator_index = -1
        self.update()

    def _owner_tw(self):
        """返回所属标签组的 QTabWidget；优先显式 owner，回退到父控件。"""
        tw = getattr(self, 'owner_tabwidget', None)
        if tw is not None:
            return tw
        return self.parentWidget()

    def refresh_group_decorations(self):
        """按分组首个标签同步组名与折叠状态，隐藏折叠组的其余标签，并在组首显示名称标签。"""
        self._finish_group_animation(apply_visibility=False)
        mw = getattr(self, 'main_window', None)
        cs = mw._content_stack_for(self._owner_tw()) if mw is not None and hasattr(mw, '_content_stack_for') else None
        if cs is None:
            return
        count = min(self.count(), cs.count())
        panes = [cs.widget(index) for index in range(count)]
        show_colors = bool(getattr(mw, 'config', {}).get('show_tab_group_markers', True))
        visible = [True] * count
        chips = {}
        grouped = set()
        current = self.currentIndex()
        for start, end, color in tab_group_runs(panes):
            head = panes[start]
            name = str(getattr(head, 'tab_group_name', '') or '').strip()
            collapsed = bool(getattr(head, 'tab_group_collapsed', False))
            if collapsed and start < current <= end:
                # 折叠组中的隐藏标签被选中时自动展开
                collapsed = False
            for index in range(start, end + 1):
                grouped.add(index)
                panes[index].tab_group_name = name
                panes[index].tab_group_collapsed = collapsed
                visible[index] = not collapsed or index == start
            size = end - start + 1
            text = (f"▸ {name}·{size}" if name else f"▸{size}") if collapsed else (name or "▾")
            tip = tr("点击展开分组") if collapsed else tr("点击折叠分组")
            chips[start] = (text, color if show_colors else '#d0d0d0', tip, bool(name))
        for index, pane in enumerate(panes):
            if index not in grouped and pane is not None:
                pane.tab_group_name = ''
                pane.tab_group_collapsed = False
        for index in range(count):
            if self.isTabVisible(index) != visible[index]:
                self.setTabVisible(index, visible[index])
            chip = self.tabButton(index, QTabBar.LeftSide)
            spec = chips.get(index)
            if spec is None:
                if isinstance(chip, _GroupChip):
                    self.setTabButton(index, QTabBar.LeftSide, None)
                    chip.deleteLater()
                continue
            if not isinstance(chip, _GroupChip):
                chip = _GroupChip(self)
                chip.setCursor(Qt.PointingHandCursor)
                chip.clicked.connect(lambda _checked=False, button=chip: self._on_group_chip_clicked(button))
                chip.set_group(*spec)
                self.setTabButton(index, QTabBar.LeftSide, chip)
            else:
                old_width = chip.sizeHint().width()
                old_has_name = chip.has_group_name
                chip.set_group(*spec)
                if chip.sizeHint().width() != old_width or chip.has_group_name != old_has_name:
                    self.setTabButton(index, QTabBar.LeftSide, chip)
                    chip.setVisible(self.isTabVisible(index))
        if self._multi_row:
            self._schedule_row_layout()

    def _on_group_chip_clicked(self, chip):
        index = self.tabAt(chip.mapToParent(QPoint(1, 1)))
        mw = getattr(self, 'main_window', None)
        if index >= 0 and mw is not None and hasattr(mw, 'toggle_tab_group_collapsed'):
            mw.toggle_tab_group_collapsed(index, self._owner_tw())

    def _on_drag_end_timeout(self):
        """拖拽结束后触发一次完整的 on_tab_changed（去抖后执行）"""
        self._is_dragging_tab = False
        if self.main_window:
            self.main_window._tab_drag_in_progress = False
            tw = self._owner_tw()
            idx = tw.currentIndex() if tw is not None else -1
            self.main_window._on_group_tab_changed(tw, idx)

    def mousePressEvent(self, event):
        # 记录拖拽起点：内容面板(对象身份)、标题、索引、按下位置；供组内重排与跨组转移使用
        self._press_content = None
        self._press_title = ""
        self._press_index = -1
        self._press_pos = None
        self._drag_button = None
        self._press_group_block = None
        self._dragging = False
        try:
            if event.button() == Qt.LeftButton and self.main_window is not None:
                # 点击本组任一标签即把该组设为活动面板：即使不切换标签，右上角按钮/终端/
                # TortoiseGit 等也能作用于用户正在操作的这一侧，而非总是左侧。
                if hasattr(self.main_window, 'set_active_pane_to_group'):
                    try:
                        self.main_window.set_active_pane_to_group(self._owner_tw())
                    except Exception:
                        pass
                idx = self.tabAt(event.pos())
                if idx >= 0:
                    self._win_drag_origin = None
                    cs = self.main_window._content_stack_for(self._owner_tw())
                    if cs is not None and idx < cs.count():
                        self._press_content = cs.widget(idx)
                        self._press_title = self.tabText(idx)
                        self._press_index = idx
                        self._press_pos = event.pos()
                        self._drag_button = Qt.LeftButton
                else:
                    # 点击标签栏右侧空白区：拖拽移动主窗口（双击仍正常新建标签）
                    self._win_drag_origin = event.globalPos()
            elif event.button() == Qt.RightButton and self.main_window is not None:
                if hasattr(self.main_window, 'set_active_pane_to_group'):
                    try:
                        self.main_window.set_active_pane_to_group(self._owner_tw())
                    except Exception:
                        pass
                idx = self.tabAt(event.pos())
                if idx >= 0:
                    cs = self.main_window._content_stack_for(self._owner_tw())
                    if cs is not None and idx < cs.count():
                        pressed_tab = cs.widget(idx)
                        if pressed_tab is not None and not bool(getattr(pressed_tab, 'is_pinned', False)):
                            block = None
                            if hasattr(self.main_window, '_get_tab_group_block_for_drag'):
                                block = self.main_window._get_tab_group_block_for_drag(self._owner_tw(), idx)
                            if block is not None:
                                self._press_group_block = block
                                self._press_content = pressed_tab
                                self._press_title = tr("整组移动")
                                self._press_index = idx
                                self._press_pos = event.pos()
                                self._drag_button = Qt.RightButton
        except Exception:
            self._press_content = None
        if self._multi_row:
            index = self.tabAt(event.pos())
            if event.button() == Qt.LeftButton and index >= 0 and self.isTabEnabled(index):
                self.setCurrentIndex(index)
            event.accept()
        else:
            super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        # 悬停追踪：更新鼠标下的标签索引，仅在活动/悬停标签显露关闭按钮
        new_hover = self.tabAt(event.pos())
        if new_hover != self.hovered_tab:
            self.hovered_tab = new_hover
            self._sync_close_visibility()
        # 在标签栏空白处按住左键拖动 → 原生拖动主窗口
        if getattr(self, '_win_drag_origin', None) is not None and (event.buttons() & Qt.LeftButton):
            from PyQt5.QtWidgets import QApplication
            if (event.globalPos() - self._win_drag_origin).manhattanLength() >= QApplication.startDragDistance():
                self._win_drag_origin = None
                start_native_window_drag(self)
                event.accept()
                return
        # 拖拽判定：左键按住并移动超过阈值 → 进入拖拽，显示跟随光标的浮动预览
        expected_btn = None
        if self._drag_button == Qt.LeftButton:
            expected_btn = Qt.LeftButton
        elif self._drag_button == Qt.RightButton:
            expected_btn = Qt.RightButton
        if (self._press_index >= 0 and expected_btn is not None and (event.buttons() & expected_btn)
                and self._press_pos is not None):
            if not self._dragging:
                try:
                    from PyQt5.QtWidgets import QApplication
                    threshold = QApplication.startDragDistance()
                except Exception:
                    threshold = 6
                if (event.pos() - self._press_pos).manhattanLength() >= threshold:
                    self._dragging = True
                    self._is_dragging_tab = True
                    if self.main_window is not None:
                        self.main_window._tab_drag_in_progress = True
            if self._dragging:
                dest_tw, dest_index = None, -1
                try:
                    if self.main_window is not None and hasattr(self.main_window, '_pane_group_hit_test'):
                        dest_tw, dest_index = self.main_window._pane_group_hit_test(event.globalPos())
                except Exception:
                    dest_tw, dest_index = None, -1
                if self.main_window is not None and hasattr(self.main_window, '_update_drag_insert_indicators'):
                    self.main_window._update_drag_insert_indicators(dest_tw, dest_index)
                self._update_drag_preview(event.globalPos(), dest_tw)
        if self._multi_row:
            self.update()
        else:
            super().mouseMoveEvent(event)

    def _update_drag_preview(self, gpos, dest_tw=None):
        """拖拽中显示跟随光标的浮动预览（标签标题气泡），并按目标组区分提示样式。"""
        if dest_tw is None:
            try:
                if self.main_window is not None and hasattr(self.main_window, '_pane_group_hit_test'):
                    dest_tw, _idx = self.main_window._pane_group_hit_test(gpos)
            except Exception:
                dest_tw = None
        prev = getattr(self, '_drag_preview', None)
        if prev is None:
            from PyQt5.QtWidgets import QLabel
            prev = QLabel(None)
            prev.setWindowFlags(Qt.ToolTip | Qt.FramelessWindowHint)
            prev.setAttribute(Qt.WA_TransparentForMouseEvents, True)
            prev.setAttribute(Qt.WA_ShowWithoutActivating, True)
            self._drag_preview = prev
        cross = (dest_tw is not None and dest_tw is not self._owner_tw())
        border_token = "@focus-border" if cross else "@widget-border"
        title = getattr(self, '_press_title', '') or tr("标签页")
        prefix = "\u21a6 " if cross else ""  # ↦ 表示将转移到另一组
        prev.setStyleSheet(_theme.qss(
            f"QLabel {{ background: @widget-bg; border: 1.5px solid {border_token};"
            f" border-radius: 6px; padding: 5px 12px; color: @widget-fg; font-size: 12px; font-weight: 500; }}"
        ))
        prev.setText(prefix + title)
        prev.adjustSize()
        prev.move(int(gpos.x()) + 14, int(gpos.y()) + 14)
        if not prev.isVisible():
            prev.show()
        prev.raise_()

    def _hide_drag_preview(self):
        prev = getattr(self, '_drag_preview', None)
        if prev is not None and prev.isVisible():
            prev.hide()

    def mouseReleaseEvent(self, event):
        self._win_drag_origin = None
        if event.button() == Qt.MiddleButton:
            # 与 VS Code、浏览器一致：中键点击标签即关闭
            index = self.tabAt(event.pos())
            if index >= 0 and self.main_window is not None and hasattr(self.main_window, 'close_tab'):
                self.main_window.close_tab(index, target_tabwidget=self._owner_tw())
            event.accept()
            return
        was_dragging = self._dragging
        drag_button = self._drag_button
        press_content = self._press_content
        press_index = self._press_index
        press_group_block = self._press_group_block
        self._press_content = None
        self._press_index = -1
        self._press_pos = None
        self._drag_button = None
        self._press_group_block = None
        self._dragging = False
        self._hide_drag_preview()
        if self.main_window is not None and hasattr(self.main_window, '_clear_drag_insert_indicators'):
            self.main_window._clear_drag_insert_indicators()
        if self._multi_row:
            event.accept()
        else:
            super().mouseReleaseEvent(event)

        if not was_dragging or press_content is None:
            # 普通点击（未触发拖拽）：清理拖拽标志即可
            if self._is_dragging_tab:
                self._is_dragging_tab = False
                if self.main_window is not None:
                    self.main_window._tab_drag_in_progress = False
            return

        owner = self._owner_tw()
        moved = False
        dest_tw, dest_index = None, -1
        try:
            if self.main_window is not None and hasattr(self.main_window, '_pane_group_hit_test'):
                dest_tw, dest_index = self.main_window._pane_group_hit_test(event.globalPos())
        except Exception:
            dest_tw, dest_index = None, -1

        if drag_button == Qt.LeftButton:
            if event.button() != Qt.LeftButton:
                if self._is_dragging_tab:
                    self._is_dragging_tab = False
                    if self.main_window is not None:
                        self.main_window._tab_drag_in_progress = False
                return

            if dest_tw is not None and dest_tw is not owner:
                # 跨组转移
                try:
                    moved = self.main_window.move_tab_across_groups(
                        owner, press_content, dest_tw, dest_index)
                except Exception as _e:
                    debug_print(f"[CrossGroupDrag] transfer failed: {_e}")
            elif dest_tw is owner:
                # 组内重排：按光标位置计算目标索引，move 到该位置（tabMoved → on_tab_moved 同步内容栈）
                try:
                    insert_slot = -1
                    if self.main_window is not None and hasattr(self.main_window, '_tabbar_insert_index_from_global'):
                        insert_slot = self.main_window._tabbar_insert_index_from_global(owner, event.globalPos())
                    if insert_slot < 0:
                        insert_slot = self.count()
                    if 0 <= press_index < self.count():
                        target = insert_slot if insert_slot <= press_index else (insert_slot - 1)
                        target = max(0, min(target, self.count() - 1))
                    else:
                        target = -1
                    if 0 <= target < self.count() and target != press_index:
                        # 单拖边界标签时，落位后应视为普通成员，不保留边界定义。
                        if bool(getattr(press_content, 'tab_group_separator_after', False)):
                            press_content.tab_group_separator_after = False
                            press_content.tab_group_separator_color = ""
                            press_content.tab_group_separator_name = ""
                        self.moveTab(press_index, target)
                        if hasattr(self.main_window, '_apply_right_neighbor_grouping_for_moved_tabs'):
                            self.main_window._apply_right_neighbor_grouping_for_moved_tabs(owner, [press_content])
                        moved = True
                except Exception as _e:
                    debug_print(f"[TabReorder] failed: {_e}")
        elif drag_button == Qt.RightButton:
            if event.button() != Qt.RightButton:
                if self._is_dragging_tab:
                    self._is_dragging_tab = False
                    if self.main_window is not None:
                        self.main_window._tab_drag_in_progress = False
                return

            if press_group_block is None:
                moved = False
            elif dest_tw is not None and dest_tw is not owner:
                try:
                    moved = self.main_window.move_tab_group_across_groups(
                        owner, press_group_block, press_content, dest_tw, dest_index)
                except Exception as _e:
                    debug_print(f"[GroupDrag] cross-group transfer failed: {_e}")
            elif dest_tw is owner:
                try:
                    moved = self.main_window.reorder_tab_group_within_group(
                        owner, press_group_block, dest_index, press_content)
                except Exception as _e:
                    debug_print(f"[GroupDrag] reorder failed: {_e}")
            # 右键拖动发生移动时，抑制这次右键菜单弹出
            if moved:
                self._suppress_context_menu_once = True

        # 结束拖拽：恢复正常刷新状态
        self._is_dragging_tab = False
        if self.main_window is not None:
            self.main_window._tab_drag_in_progress = False
        if not moved:
            # 未发生移动：补一次当前组的 tab_changed，恢复正常刷新
            try:
                self.main_window._on_group_tab_changed(owner, owner.currentIndex())
            except Exception:
                pass

    def consume_context_menu_suppression(self):
        if self._suppress_context_menu_once:
            self._suppress_context_menu_once = False
            return True
        return False
    
    def event(self, event):
        # 拦截悬停与双击事件，确保鼠标在子控件（如关闭按钮）上移动时仍准确同步悬停态
        ev_type = event.type()
        if ev_type == QEvent.HoverMove:
            new_hover = self.tabAt(event.pos())
            if new_hover != self.hovered_tab:
                self.hovered_tab = new_hover
                self._sync_close_visibility()
        elif ev_type == QEvent.HoverLeave:
            if self.hovered_tab != -1:
                self.hovered_tab = -1
                self._sync_close_visibility()
        if self._multi_row and ev_type == QEvent.ToolTip:
            index = self.tabAt(event.pos())
            if index >= 0 and self.tabToolTip(index):
                QToolTip.showText(event.globalPos(), self.tabToolTip(index), self, self.tabRect(index))
            else:
                QToolTip.hideText()
            return True
        if event.type() == QEvent.MouseButtonDblClick:
            debug_print(f"[DEBUG] TabBar event: MouseButtonDblClick")
            self.mouseDoubleClickEvent(event)
            return True
        return super().event(event)

    def wheelEvent(self, event):
        # Qt 5.15 的默认滚轮切换只跳过禁用标签，会选中折叠分组中被隐藏的标签并导致分组自动展开；
        # 这里只在可见且可用的标签之间切换，保持分组折叠状态不变。
        delta = event.angleDelta()
        step = delta.x() if abs(delta.x()) > abs(delta.y()) else delta.y()
        if step == 0:
            event.ignore()
            return
        now = monotonic()
        if (self._last_wheel_switch is not None
                and now - self._last_wheel_switch < _TAB_WHEEL_INTERVAL_SECONDS):
            self._wheel_remainder = 0
            event.accept()
            return
        # 触控板小增量累计满一格才切换；多格事件也只切换一次。
        pending = self._wheel_remainder
        if pending and (pending > 0) != (step > 0):
            pending = 0
        pending += step
        notches = int(pending / 120)
        self._wheel_remainder = pending - notches * 120
        if notches == 0:
            event.accept()
            return
        offset = -1 if step > 0 else 1
        index = self.currentIndex() + offset
        while 0 <= index < self.count():
            if self.isTabVisible(index) and self.isTabEnabled(index):
                self._last_wheel_switch = now
                self.setCurrentIndex(index)
                break
            index += offset
        event.accept()
    
    def mouseDoubleClickEvent(self, event):
        debug_print(f"[DEBUG] TabBar double click event triggered")
        # 获取点击位置
        pos = event.pos()
        # 判断是否点在空白区域（没有点在任何标签页上）
        clicked_tab = self.tabAt(pos)
        debug_print(f"[DEBUG] Clicked tab: {clicked_tab}, pos: ({pos.x()}, {pos.y()}), count: {self.count()}")
        
        # 如果点击在空白区域，或点击在最后一个标签右侧的空白处
        is_blank = clicked_tab == -1
        if not self._multi_row and not is_blank and self.count() > 0:
            # 检查是否点击在最后一个标签页的右侧
            last_tab_rect = self.tabRect(self.count() - 1)
            debug_print(f"[DEBUG] Last tab right edge: {last_tab_rect.right()}")
            if pos.x() > last_tab_rect.right():
                is_blank = True
        
        debug_print(f"[DEBUG] Is blank area: {is_blank}, has main_window: {self.main_window is not None}")
        
        if is_blank:
            # 点击在空白区域，打开新标签页（归属当前标签组）
            if self.main_window and hasattr(self.main_window, 'add_new_tab'):
                debug_print(f"[DEBUG] Opening new tab from TabBar...")
                self.main_window.add_new_tab(target_tabwidget=self._owner_tw())
                event.accept()
                return
        
        # 如果点击在标签页上，调用默认行为
        super().mouseDoubleClickEvent(event)
    
    def leaveEvent(self, event):
        """鼠标离开标签栏"""
        if self.hovered_tab != -1:
            self.hovered_tab = -1
            self._sync_close_visibility()
        super().leaveEvent(event)
    
    def _make_close_btn(self, index):
        """创建关闭按钮：固定预留空间避免抖动，默认仅在活动或悬停标签显现，消除满屏 × 视觉噪音。"""
        from PyQt5.QtWidgets import QGraphicsOpacityEffect, QStyle
        close_btn = QToolButton(self)
        close_btn.setToolTip(tr('关闭标签'))
        scale = float(getattr(getattr(self, 'main_window', None), 'dpi_scale', 1.0))
        tab_close_btn_size = max(16, int(16 * scale))
        _set_tool_icon(close_btn, 'window-close', QStyle.SP_TitleBarCloseButton, max(12, int(12 * scale)))
        close_btn.setFixedSize(tab_close_btn_size, tab_close_btn_size)
        effect = QGraphicsOpacityEffect(close_btn)
        effect.setOpacity(1.0 if index == self.currentIndex() else 0.0)
        close_btn.setGraphicsEffect(effect)
        close_btn._close_opacity = effect
        _theme.bind_style(close_btn, """
            QToolButton {
                border: none;
                background: transparent;
                padding: 0px;
                margin: 0px;
                border-radius: 4px;
            }
            QToolButton:hover {
                background: @toolbar-hover-bg;
            }
            QToolButton:pressed {
                background: @toolbar-active-bg;
            }
        """)
        def _on_click(_checked=False, btn=close_btn, tabbar=self):
            # 通过按钮在 TabBar 中的位置反查标签索引，避免 PyQt 对象包装导致的身份比较失效
            tab_index = tabbar.tabAt(btn.mapToParent(QPoint(1, 1)))
            if tab_index < 0:
                tab_index = tabbar.tabAt(btn.pos())
            if tab_index >= 0 and tabbar.main_window and hasattr(tabbar.main_window, 'close_tab'):
                tabbar.main_window.close_tab(tab_index, target_tabwidget=tabbar._owner_tw())
        close_btn.clicked.connect(_on_click)
        return close_btn

    def _sync_close_visibility(self):
        """仅让当前活动标签与鼠标悬停标签显示关闭图标，保持其余标签安静整洁。"""
        current = self.currentIndex()
        hovered = getattr(self, 'hovered_tab', -1)
        changed = False
        for index in range(self.count()):
            button = self.tabButton(index, QTabBar.RightSide)
            effect = getattr(button, '_close_opacity', None) if button is not None else None
            if effect is None:
                continue
            target = 0.95 if (index == current or index == hovered) else 0.0
            if effect.opacity() != target:
                effect.setOpacity(target)
                changed = True
        if changed:
            self.update()

    def _sync_close_icons(self, *_args):
        """当前标签的关闭按钮按当前标签文字色着色（深色主题的当前标签是白底），其余按主题图标色。"""
        from PyQt5.QtWidgets import QStyle
        current = self.currentIndex()
        for index in range(self.count()):
            button = self.tabButton(index, QTabBar.RightSide)
            spec = button.property('tabexIconSpec') if button is not None else None
            if not spec:
                continue
            tone = 'tab-active' if index == current else ''
            if spec[3] != tone:
                _set_tool_icon(button, spec[0], QStyle.StandardPixmap(spec[1]), spec[2], tone or None)
        self._sync_close_visibility()

    def tabInserted(self, index):
        """标签添加时自动附加关闭按钮"""
        self._group_target_visibility = {}
        self._finish_group_animation()
        super().tabInserted(index)
        close_btn = self._make_close_btn(index)
        self.setTabButton(index, QTabBar.RightSide, close_btn)
        self._sync_close_icons()
        self._schedule_labels()
        if self._multi_row:
            self._schedule_row_layout()

    def tabRemoved(self, index):
        self._group_target_visibility = {}
        self._finish_group_animation()
        super().tabRemoved(index)
        self._sync_close_icons()
        self.refresh_group_decorations()
        self._schedule_labels()
        if self._multi_row:
            self._schedule_row_layout()

    def _schedule_labels(self):
        owner = getattr(self, 'main_window', None)
        if owner is not None and hasattr(owner, '_schedule_tab_labels'):
            owner._schedule_tab_labels()

    def close_tab_at_index(self, index):
        """关闭指定索引的标签页"""
        if self.main_window and hasattr(self.main_window, 'close_tab'):
            self.main_window.close_tab(index)

    def show_close_button_under_cursor(self):
        """关闭标签后重建所有按钮（索引已变化）"""
        for i in range(self.count()):
            if self.tabButton(i, QTabBar.RightSide) is None:
                close_btn = self._make_close_btn(i)
                self.setTabButton(i, QTabBar.RightSide, close_btn)
        self._sync_close_icons()
    
    def on_tab_moved(self, from_index, to_index):
        """标签页移动后的处理，同步所属组的 content_stack；固定标签逻辑仅适用于左侧组。"""
        self._group_target_visibility = {}
        self._finish_group_animation()
        # moveTab 会静默改动当前索引（不发 currentChanged）
        self._sync_close_icons()
        if getattr(self, '_sorting_pinned_tabs', False):
            return
        if not self.main_window:
            return
        debug_print(f"[TabMoved] Moving tab from {from_index} to {to_index}")
        # 标记拖拽进行中，通知 on_tab_changed 跳过重型操作
        self._is_dragging_tab = True
        self.main_window._tab_drag_in_progress = True
        self._drag_end_timer.start(150)  # 重置去抖计时器
        tw = self._owner_tw()
        # 同步移动所属组 content_stack 中的对应内容
        content_stack = self.main_window._content_stack_for(tw)
        if content_stack is not None:
            moved_widget = content_stack.widget(from_index)
            if moved_widget:
                content_stack.removeWidget(moved_widget)
                content_stack.insertWidget(to_index, moved_widget)
                debug_print(f"[TabMoved] Synced content_stack: moved widget from {from_index} to {to_index}")
        try:
            self.main_window._apply_tab_grouping_for_pane(tw)
        except Exception:
            pass
        # 移动后自动检测鼠标下的tab并显示关闭按钮
        self.show_close_button_under_cursor()
        self._schedule_labels()
        # 固定标签纠正仅适用于左侧主标签组
        if tw is not self.main_window.tab_widget:
            return
        # 获取被移动的标签页：tab_widget 的页面只是占位，真实标签在已同步的 content_stack
        if content_stack is None:
            return
        moved_tab = content_stack.widget(to_index)
        if not moved_tab:
            return
        is_pinned = getattr(moved_tab, 'is_pinned', False)
        pinned_count = 0
        for i in range(self.count()):
            tab = content_stack.widget(i)
            if tab and getattr(tab, 'is_pinned', False):
                pinned_count += 1
        
        # 如果是固定标签页移动到非固定区域，或非固定标签页移动到固定区域，需要纠正
        if is_pinned and to_index >= pinned_count:
            # 固定标签页不能移动到非固定区域，移回固定区域末尾
            self.moveTab(to_index, pinned_count - 1)
        elif not is_pinned and to_index < pinned_count:
            # 非固定标签页不能移动到固定区域，移到非固定区域开头
            self.moveTab(to_index, pinned_count)
