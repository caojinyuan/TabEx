"""主窗口标题栏与工具按钮的构建。"""

from PyQt5.QtCore import pyqtSignal, QPoint, QPointF, Qt
from PyQt5.QtWidgets import (
    QApplication, QFrame, QGridLayout, QHBoxLayout, QLabel, QMenu, QProgressBar, QPushButton, QScrollArea,
    QToolButton, QVBoxLayout, QWidget,
)

from . import theme as _theme
from .commands import bind_command_button, bind_window_button
from .constants import ENABLE_AI_MCP
from .hotkeys import _toolbar_hotkey_tooltip
from .i18n import tr
from .native_titlebar import start_native_window_drag
from .title_shortcuts import TitleShortcutBar
from .widgets import _refresh_menu_action_icons, _set_tool_icon
from .worktime_report import ClockTip


class _ClockCard(QWidget):
    def __init__(self, parent, tip, hint):
        super().__init__(parent, Qt.ToolTip | Qt.FramelessWindowHint | Qt.WindowTransparentForInput)
        self.setAttribute(Qt.WA_TranslucentBackground)
        self.setAttribute(Qt.WA_ShowWithoutActivating)
        self.setAttribute(Qt.WA_TransparentForMouseEvents)
        self.setObjectName('clockPopup')
        self.setFont(_theme.ui_font())
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        panel = QFrame(self)
        panel.setObjectName('clockCard')
        outer.addWidget(panel)
        grid = QGridLayout(panel)
        grid.setContentsMargins(18, 12, 18, 16)
        grid.setHorizontalSpacing(24)
        grid.setVerticalSpacing(8)
        grid.setColumnStretch(1, 1)
        panel.setMinimumWidth(self.fontMetrics().height() * 13)
        accent = _theme.fg('#B45309' if tip.warning else '#087F75')
        if _theme.is_high_contrast():
            accent = _theme.color('link-fg')
        _theme.bind_style(self, """
            QWidget#clockPopup { background: transparent; }
            QFrame#clockCard { background: @surface-card; border: 1px solid @chrome-border; border-radius: 12px; }
            QLabel { background: transparent; border: none; color: @fg-muted;
                     font-family: "Microsoft YaHei UI"; font-size: 10pt; }
            QLabel#clockTime { color: @fg; font-family: "Segoe UI Semibold"; font-size: 21pt; }
            QLabel#clockTitle { color: @fg; font-size: 13pt; font-weight: 600; }
            QLabel#clockValue { color: @fg; }
            QLabel#clockCaption { color: %s; }
            QProgressBar { border: none; background: @chrome-border; border-radius: 2px; }
            QProgressBar::chunk { background: %s; border-radius: 2px; }
        """ % (accent, accent))

        def label(text, name=''):
            widget = QLabel(text, panel)
            widget.setObjectName(name)
            widget.setTextFormat(Qt.PlainText)
            return widget

        if tip.caption:
            grid.addWidget(label(tip.title, 'clockTime'), 0, 0)
            grid.addWidget(label(tip.caption, 'clockCaption'), 0, 1, Qt.AlignRight | Qt.AlignVCenter)
        else:
            grid.addWidget(label(tip.title, 'clockTitle'), 0, 0, 1, 2)
        if tip.progress is not None:
            bar = QProgressBar(panel)
            bar.setTextVisible(False)
            bar.setRange(0, 1000)
            bar.setValue(tip.progress)
            bar.setFixedHeight(4)
            grid.addWidget(bar, 1, 0, 1, 2)
            grid.setRowMinimumHeight(2, 2)
        for row, (key, value) in enumerate(tip.rows, 3):
            grid.addWidget(label(key), row, 0)
            grid.addWidget(label(value, 'clockValue'), row, 1, Qt.AlignRight | Qt.AlignVCenter)
        if hint or not tip.rows:
            footer = label(hint or tr('点击打开工时记录'))
            if hint:
                footer.setWordWrap(True)
                footer.setMaximumWidth(300)
            grid.addWidget(footer, grid.rowCount(), 0, 1, 2)
        self.adjustSize()

    def present(self, button):
        anchor = button.mapToGlobal(QPoint(0, button.height() + 5))
        area = (QApplication.screenAt(anchor) or QApplication.primaryScreen()).availableGeometry()
        x = min(anchor.x(), area.right() - self.width() + 1)
        y = anchor.y()
        if y + self.height() > area.bottom() + 1:
            y = button.mapToGlobal(QPoint(0, -self.height() - 5)).y()
        self.move(max(area.left(), x), max(area.top(), y))
        self.show()


class _WorkTimeButton(QToolButton):
    def __init__(self, parent):
        super().__init__(parent)
        self._card = None
        self.set_clock_tip(ClockTip(tr('工时记录')))
        self.pressed.connect(self._hide_tip)

    def set_clock_tip(self, tip, hint=''):
        if getattr(self, '_tip', None) == tip and self._hint == hint:
            return
        self._tip, self._hint = tip, hint
        self.setAccessibleDescription('\n'.join([tip.title, tip.caption, *(' '.join(row) for row in tip.rows), hint]))
        if self._card is not None:
            self._hide_tip()
            self._show_tip()

    def _show_tip(self):
        if self._card is None and not QApplication.mouseButtons():
            self._card = _ClockCard(self, self._tip, self._hint)
            self._card.present(self)

    def _hide_tip(self):
        if self._card is not None:
            self._card.hide()
            self._card.deleteLater()
            self._card = None

    def enterEvent(self, event):
        super().enterEvent(event)
        self._show_tip()

    def hideEvent(self, event):
        self._hide_tip()
        super().hideEvent(event)

    def leaveEvent(self, event):
        self._hide_tip()
        super().leaveEvent(event)


class _WindowDragGrip(QWidget):
    """常驻标题栏的精简拖动手柄（不被工具栏溢出挤压）：绘制 2×3 微点纹，支持直接拖动与双击最大化。"""

    def __init__(self, parent=None, show_dots=True):
        super().__init__(parent)
        self._show_dots = bool(show_dots)
        self._hovered = False
        self.setCursor(Qt.SizeAllCursor)
        self.setToolTip(tr("按住拖动窗口（双击最大化/还原）"))

    def enterEvent(self, event):
        self._hovered = True
        self.update()
        super().enterEvent(event)

    def leaveEvent(self, event):
        self._hovered = False
        self.update()
        super().leaveEvent(event)

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            if start_native_window_drag(self):
                event.accept()
                return
        super().mousePressEvent(event)

    def mouseDoubleClickEvent(self, event):
        if event.button() == Qt.LeftButton:
            win = self.window()
            if win is not None:
                if win.isMaximized():
                    win.showNormal()
                else:
                    win.showMaximized()
                event.accept()
                return
        super().mouseDoubleClickEvent(event)

    def paintEvent(self, event):
        if not self._show_dots:
            return
        from PyQt5.QtGui import QPainter
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setPen(Qt.NoPen)
        col = _theme.qcolor('titlebar-fg' if self._hovered else 'drag-grip-fg')
        painter.setBrush(col)
        cx = self.width() / 2.0
        cy = self.height() / 2.0
        r = 1.25
        for dx in (-2.6, 2.6):
            for dy in (-4.8, 0.0, 4.8):
                painter.drawEllipse(QPointF(cx + dx, cy + dy), r, r)
        painter.end()


class _DraggableTitleLabel(QLabel):
    """标题栏状态芯片：保留悬停提示，同时按住左键拖动即可移动主窗口。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._drag_origin = None

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self._drag_origin = event.globalPos()
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event):
        if self._drag_origin is not None and (event.buttons() & Qt.LeftButton):
            if (event.globalPos() - self._drag_origin).manhattanLength() >= QApplication.startDragDistance():
                self._drag_origin = None
                start_native_window_drag(self)
                event.accept()
                return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event):
        self._drag_origin = None
        super().mouseReleaseEvent(event)

    def mouseDoubleClickEvent(self, event):
        if event.button() == Qt.LeftButton:
            win = self.window()
            if win is not None:
                if win.isMaximized():
                    win.showNormal()
                else:
                    win.showMaximized()
                event.accept()
                return
        super().mouseDoubleClickEvent(event)


class _ResourceChipLabel(QLabel):
    """可点击的顶部资源状态标签，保持 QLabel 原有外观与尺寸语义。"""
    clicked = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self._pressed = False
        self.setCursor(Qt.PointingHandCursor)

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self._pressed = True
            event.accept()
            return
        super().mousePressEvent(event)

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.LeftButton and self._pressed:
            self._pressed = False
            if self.rect().contains(event.pos()):
                self.clicked.emit()
            event.accept()
            return
        super().mouseReleaseEvent(event)


class TitlebarMixin:
    """由 MainWindow 继承；按钮外观统一由主题样式和图标决定。"""

    def create_custom_titlebar(self, main_layout):
        """创建启动区和工具按钮的一行标题栏。"""
        # 根据DPI调整工具栏高度（多 1px 给底部分隔线）
        titlebar_height = int(36 * getattr(self, 'dpi_scale', 1.0)) + 1
        titlebar = QWidget()
        titlebar.setObjectName('tabexTitleBar')
        titlebar.setFixedHeight(titlebar_height)
        # Windows 11 下系统标题栏与工具栏同色（见 theme.apply_window_frame），合成 VS Code 式的标题区
        _theme.bind_style(titlebar, "* { background-color: @titlebar-bg; }"
                                    "QWidget#tabexTitleBar { border-bottom: 1px solid @titlebar-border; }")
        titlebar_layout = QHBoxLayout(titlebar)
        titlebar_layout.setContentsMargins(6, 0, 4, 0)
        titlebar_layout.setSpacing(2)
        self.titlebar_drag_space = _WindowDragGrip(titlebar, show_dots=True)
        self.titlebar_drag_space.setFixedWidth(int(26 * self.dpi_scale))
        titlebar_layout.addWidget(self.titlebar_drag_space)

        # 工时按钮固定在左上角，不放进滚动区，窗口变窄时也不会被裁掉
        from PyQt5.QtWidgets import QStyle
        self.worktime_button = _WorkTimeButton(titlebar)
        self.worktime_button.setToolButtonStyle(Qt.ToolButtonIconOnly)
        size = int(28 * self.dpi_scale)
        self.worktime_button.setFixedSize(size, size)
        self.worktime_button.setFocusPolicy(Qt.NoFocus)
        self.worktime_button.setCursor(Qt.PointingHandCursor)
        _set_tool_icon(self.worktime_button, 'menu-worktime', QStyle.SP_FileDialogInfoView,
                       max(14, int(16 * self.dpi_scale)))
        self.worktime_button.setAccessibleName(tr('点击打开工时记录'))
        _theme.bind_style(
            self.worktime_button,
            "QToolButton { background: transparent; border: none; border-radius: 7px; padding: 0; }"
            "QToolButton:hover { background: @toolbar-hover-bg; }")
        self.worktime_button.clicked.connect(lambda: self.show_worktime())
        self.worktime_button.setVisible(bool(getattr(self, 'config', {}).get('enable_worktime', True)))
        titlebar_layout.addWidget(self.worktime_button, 0, Qt.AlignVCenter)
        titlebar_layout.addSpacing(4)

        self.toolbar_scroll = QScrollArea(titlebar)
        self.toolbar_scroll.setFrameShape(QFrame.NoFrame)
        self.toolbar_scroll.setWidgetResizable(True)
        self.toolbar_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.toolbar_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.toolbar_scroll.setMinimumWidth(0)
        tools = self.titlebar_tools = QWidget()
        tools_layout = QHBoxLayout(tools)
        tools_layout.setContentsMargins(0, 0, 0, 0)
        tools_layout.setSpacing(3)
        self.resource_label = QFrame(tools)
        self.resource_label.setObjectName('resourceChip')
        self.resource_label.setAttribute(Qt.WA_Hover, True)
        self.resource_label.setCursor(Qt.PointingHandCursor)
        _theme.bind_style(
            self.resource_label,
            "QFrame#resourceChip { background: @resource-chip-bg;"
            " border: 1px solid @chrome-border; border-radius: 6px; }"
            "QFrame#resourceChip:hover { background: @toolbar-hover-bg; border-color: @focus-border; }"
            "QLabel { color: @titlebar-fg; background: transparent; border: none; padding: 0; }"
            "QFrame#resourceChipSeparator { background: @chrome-border; border: none; }"
        )
        resource_layout = QHBoxLayout(self.resource_label)
        resource_layout.setContentsMargins(7, 2, 7, 2)
        resource_layout.setSpacing(6)
        self.cpu_usage_label = _ResourceChipLabel(self.resource_label)
        self.memory_usage_label = _ResourceChipLabel(self.resource_label)
        self.resource_separator = QFrame(self.resource_label)
        self.resource_separator.setObjectName('resourceChipSeparator')
        self.resource_separator.setFixedSize(1, max(10, int(12 * self.dpi_scale)))
        for widget in (self.cpu_usage_label, self.resource_separator, self.memory_usage_label):
            resource_layout.addWidget(widget, 0, Qt.AlignVCenter)
        for label in (self.cpu_usage_label, self.memory_usage_label):
            label.clicked.connect(lambda: self.show_resource_details_popup(anchor=self.resource_label))
        self.resource_label.hide()
        tools_layout.addWidget(self.resource_label, 0, Qt.AlignVCenter)
        self.git_status_label = _DraggableTitleLabel(tools)
        self.folder_size_label = _DraggableTitleLabel(tools)
        _theme.bind_style(self.git_status_label,
                          "QLabel { color: @titlebar-fg; background: @resource-chip-bg;"
                          " border: 1px solid @chrome-border; border-radius: 6px; padding: 2px 8px; }")
        _theme.bind_style(self.folder_size_label,
                          "QLabel { color: @titlebar-fg; padding: 0 4px; }")
        for label in (self.git_status_label, self.folder_size_label):
            label.hide()
            tools_layout.addWidget(label, 0, Qt.AlignVCenter)
        self.git_status_label.setMaximumWidth(int(420 * self.dpi_scale))
        self.folder_size_label.setMaximumWidth(int(360 * self.dpi_scale))
        tools_layout.addStretch(1)
        self.toolbar_scroll.setWidget(tools)
        scrollbar = self.toolbar_scroll.horizontalScrollBar()
        # Clip the left side first when the available width changes.
        scrollbar.rangeChanged.connect(lambda low, high: scrollbar.setValue(high))
        titlebar_layout.addWidget(self.toolbar_scroll, 1)
        # 右侧常驻拖动缓冲带（工具栏满载溢出时仍保留与系统按钮相邻的抓手区）
        self.titlebar_right_drag_space = _WindowDragGrip(titlebar, show_dots=False)
        self.titlebar_right_drag_space.setFixedWidth(int(22 * self.dpi_scale))
        titlebar_layout.addWidget(self.titlebar_right_drag_space)
        titlebar_layout = tools_layout
        
        # 保存引用（兼容其他代码对 titlebar_widget 的引用）
        self.titlebar_widget = titlebar
        
        # TortoiseGit 按钮（可在设置中启用/禁用）
        btn_size = int(32 * getattr(self, 'dpi_scale', 1.0))

        # 标题栏快捷方式区域（位于 Git 按钮左侧）：与工具栏按钮同尺寸、同图标大小
        icon_size = max(16, int(16 * getattr(self, 'dpi_scale', 1.0)))
        self.title_shortcut_bar = TitleShortcutBar(self, icon_size=icon_size, button_size=btn_size)
        self.title_shortcut_bar.shortcutDropped.connect(self.on_title_shortcut_dropped)
        self.title_shortcut_bar.shortcutClicked.connect(self.open_title_shortcut)
        self.title_shortcut_bar.shortcutsChanged.connect(self.on_title_shortcuts_changed)
        self.refresh_title_shortcuts_ui()
        titlebar_layout.addWidget(self.title_shortcut_bar)

        # 快捷方式区域与 Git 区域分隔线
        self.shortcut_git_separator = QFrame()
        self.shortcut_git_separator.setFrameShape(QFrame.VLine)
        self.shortcut_git_separator.setFrameShadow(QFrame.Plain)
        _theme.bind_style(self.shortcut_git_separator, "background-color: @chrome-border; max-width: 1px;")
        self.shortcut_git_separator.setFixedWidth(1)
        self.shortcut_git_separator.setFixedHeight(int(20 * getattr(self, 'dpi_scale', 1.0)))
        titlebar_layout.addWidget(self.shortcut_git_separator)
        
        # Git Log 按钮
        self.git_log_button = QPushButton("🐢")
        self.git_log_button.setToolTip(tr("打开 TortoiseGit 日志"))
        self.git_log_button.setFixedSize(btn_size, btn_size)
        bind_window_button(self, 'git_log_button')
        titlebar_layout.addWidget(self.git_log_button)
        
        # Git Commit 按钮
        self.git_commit_button = QPushButton("📤")
        self.git_commit_button.setToolTip(tr("打开 TortoiseGit 提交窗口"))
        self.git_commit_button.setFixedSize(btn_size, btn_size)
        bind_window_button(self, 'git_commit_button')
        titlebar_layout.addWidget(self.git_commit_button)

        # Git 与终端/工具按钮组之间的分隔线
        self.git_tools_separator = QFrame()
        self.git_tools_separator.setFrameShape(QFrame.VLine)
        self.git_tools_separator.setFrameShadow(QFrame.Plain)
        _theme.bind_style(self.git_tools_separator, "background-color: @chrome-border; max-width: 1px;")
        self.git_tools_separator.setFixedWidth(1)
        self.git_tools_separator.setFixedHeight(int(20 * getattr(self, 'dpi_scale', 1.0)))
        titlebar_layout.addWidget(self.git_tools_separator)

        # 终端/工具按钮组（位于 Git 按钮右侧）：四个按钮直接展开，一键打开
        self.cmd_button = QPushButton("CMD")
        self.cmd_button.setToolTip(tr("在当前标签页路径打开 cmd"))
        self.cmd_button.setFixedSize(btn_size, btn_size)
        bind_window_button(self, 'cmd_button')
        titlebar_layout.addWidget(self.cmd_button)

        self.powershell_button = QPushButton("PS")
        self.powershell_button.setToolTip(tr("在当前标签页路径打开 PowerShell"))
        self.powershell_button.setFixedSize(btn_size, btn_size)
        bind_window_button(self, 'powershell_button')
        titlebar_layout.addWidget(self.powershell_button)

        self.git_bash_button = QPushButton("GB")
        self.git_bash_button.setToolTip(tr("在当前标签页路径打开 Git Bash"))
        self.git_bash_button.setFixedSize(btn_size, btn_size)
        bind_window_button(self, 'git_bash_button')
        titlebar_layout.addWidget(self.git_bash_button)

        self.calculator_button = QPushButton("CAL")
        self.calculator_button.setToolTip(tr("打开计算器"))
        self.calculator_button.setFixedSize(btn_size, btn_size)
        bind_window_button(self, 'calculator_button')
        titlebar_layout.addWidget(self.calculator_button)

        
        # 分隔线（可选）
        separator = QFrame()
        separator.setFrameShape(QFrame.VLine)
        separator.setFrameShadow(QFrame.Plain)
        _theme.bind_style(separator, "background-color: @chrome-border; max-width: 1px;")
        separator.setFixedWidth(1)
        separator.setFixedHeight(int(20 * getattr(self, 'dpi_scale', 1.0)))
        titlebar_layout.addWidget(separator)
        
        # 标签栏导航按钮（从标签栏移到这里）
        # 后退按钮
        self.back_button = QPushButton("◀")
        self.back_button.setToolTip(_toolbar_hotkey_tooltip(self, 'back_button'))
        self.back_button.setFixedSize(btn_size, btn_size)
        bind_window_button(self, 'back_button')
        self.back_button.setEnabled(False)
        titlebar_layout.addWidget(self.back_button)
        
        # 前进按钮
        self.forward_button = QPushButton("▶")
        self.forward_button.setToolTip(_toolbar_hotkey_tooltip(self, 'forward_button'))
        self.forward_button.setFixedSize(btn_size, btn_size)
        bind_window_button(self, 'forward_button')
        self.forward_button.setEnabled(False)
        titlebar_layout.addWidget(self.forward_button)
        
        # 新建标签页按钮
        self.add_tab_button = QPushButton("+")
        self.add_tab_button.setToolTip(_toolbar_hotkey_tooltip(self, 'add_tab_button'))
        self.add_tab_button.setFixedSize(btn_size, btn_size)
        bind_window_button(self, 'add_tab_button')
        titlebar_layout.addWidget(self.add_tab_button)
        
        # 恢复标签页按钮
        self.reopen_tab_button = QPushButton("↺")
        self.reopen_tab_button.setToolTip(_toolbar_hotkey_tooltip(self, 'reopen_tab_button'))
        self.reopen_tab_button.setFixedSize(btn_size, btn_size)
        bind_window_button(self, 'reopen_tab_button')
        self.reopen_tab_button.setEnabled(False)
        titlebar_layout.addWidget(self.reopen_tab_button)

        from PyQt5.QtWidgets import QStyle

        # 搜索/工作区功能与导航按钮组之间的分隔线
        view_separator = QFrame()
        view_separator.setFrameShape(QFrame.VLine)
        view_separator.setFrameShadow(QFrame.Plain)
        _theme.bind_style(view_separator, "background-color: @chrome-border; max-width: 1px;")
        view_separator.setFixedWidth(1)
        view_separator.setFixedHeight(int(18 * getattr(self, 'dpi_scale', 1.0)))
        titlebar_layout.addWidget(view_separator)

        # 搜索按钮
        self.search_button = QPushButton("⌕")
        self.search_button.setToolTip(_toolbar_hotkey_tooltip(self, 'search_button'))
        self.search_button.setFixedSize(btn_size, btn_size)
        bind_window_button(self, 'search_button')
        titlebar_layout.addWidget(self.search_button)

        self.workspace_tools_button = QToolButton(self)
        self.workspace_tools_button.setText(tr("工具"))
        self.workspace_tools_button.setToolTip(tr("工作区与文件工具"))
        _set_tool_icon(self.workspace_tools_button, 'workspace-tools', QStyle.SP_FileDialogDetailedView)
        self.workspace_tools_button.setFixedSize(btn_size, btn_size)
        self.workspace_tools_button.setPopupMode(QToolButton.InstantPopup)
        # 父对象用主窗口而非按钮，否则会继承标题栏的 `*` 底色样式，分节标题和悬停高亮都画不出来
        tools_menu = QMenu(self)
        self._populate_workspace_tools_menu(tools_menu)
        _theme.apply_menu_style(tools_menu)
        self.workspace_tools_menu = tools_menu
        self.workspace_tools_button.setMenu(tools_menu)
        tools_menu.setToolTipsVisible(True)
        tools_menu.aboutToShow.connect(lambda: (
            _theme.apply_menu_style(tools_menu),
            _refresh_menu_action_icons(tools_menu),
            self._refresh_context_actions(),
        ))
        titlebar_layout.addWidget(self.workspace_tools_button)

        self.file_tasks_button = QToolButton(self)
        self.file_tasks_button.setFixedSize(int(64 * self.dpi_scale), btn_size)
        self.file_tasks_button.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        bind_command_button(self, self.file_tasks_button, 'toggle_file_tasks')
        titlebar_layout.addWidget(self.file_tasks_button)
        self._update_task_indicator()

        # 插入分组按钮
        self.insert_group_btn = QPushButton("☰")
        self.insert_group_btn.setToolTip(_toolbar_hotkey_tooltip(self, 'insert_group_btn'))
        self.insert_group_btn.setFixedSize(btn_size, btn_size)
        bind_window_button(self, 'insert_group_btn')
        titlebar_layout.addWidget(self.insert_group_btn)
        
        # 分屏对比按钮（切换右侧第二个独立浏览面板）
        self.split_view_btn = QPushButton("◫")
        self.split_view_btn.setToolTip(_toolbar_hotkey_tooltip(self, 'split_view_btn'))
        self.split_view_btn.setFixedSize(btn_size, btn_size)
        self.split_view_btn.setCheckable(True)
        bind_window_button(self, 'split_view_btn')
        titlebar_layout.addWidget(self.split_view_btn)
        
        # 书签管理按钮
        bookmark_btn = QPushButton("★")
        bookmark_btn.setToolTip(tr("书签管理"))
        bind_window_button(self, 'bookmark_button', bookmark_btn)
        titlebar_layout.addWidget(bookmark_btn)

        # 系统设置与 AI 分隔线
        sys_separator = QFrame()
        sys_separator.setFrameShape(QFrame.VLine)
        sys_separator.setFrameShadow(QFrame.Plain)
        _theme.bind_style(sys_separator, "background-color: @chrome-border; max-width: 1px;")
        sys_separator.setFixedWidth(1)
        sys_separator.setFixedHeight(int(18 * getattr(self, 'dpi_scale', 1.0)))
        titlebar_layout.addWidget(sys_separator)
        
        # 设置按钮
        settings_btn = QPushButton("⚙")
        settings_btn.setToolTip(tr("设置"))
        bind_window_button(self, 'settings_button', settings_btn)
        titlebar_layout.addWidget(settings_btn)

        # AI 助手面板切换按钮
        self.ai_chat_btn = QPushButton("🤖")
        self.ai_chat_btn.setToolTip(tr("AI 助手面板"))
        self.ai_chat_btn.setCheckable(True)
        bind_window_button(self, 'ai_chat_btn')
        # 初始化时同步按钮状态
        chat_config = self.config.get("ai_chat", {})
        panel_visible = chat_config.get("panel_visible", False)
        ai_enabled = chat_config.get("enabled", True)
        self.ai_chat_btn.setChecked(panel_visible)
        self.ai_chat_btn.setVisible(ENABLE_AI_MCP and ai_enabled)
        titlebar_layout.addWidget(self.ai_chat_btn)
        
        # 系统原生标题栏已提供最小化/最大化/关闭按钮，无需自定义。
        # 按钮外观统一在此由主题样式和图标决定，前面创建时不再单独设置样式。
        icons = (
            (self.git_log_button, 'app-tortoisegit-log', QStyle.SP_DirLinkIcon),
            (self.git_commit_button, 'app-tortoisegit-commit', QStyle.SP_ArrowUp),
            (self.git_bash_button, 'app-git-bash', QStyle.SP_ComputerIcon),
            (self.cmd_button, 'app-cmd', QStyle.SP_ComputerIcon),
            (self.powershell_button, 'app-powershell', QStyle.SP_DesktopIcon),
            (self.calculator_button, 'accessories-calculator', QStyle.SP_FileDialogDetailedView),
            (self.back_button, 'go-previous', QStyle.SP_ArrowBack),
            (self.forward_button, 'go-next', QStyle.SP_ArrowForward),
            (self.add_tab_button, 'tab-new', QStyle.SP_FileDialogNewFolder),
            (self.reopen_tab_button, 'edit-undo', QStyle.SP_BrowserReload),
            (self.search_button, 'edit-find', QStyle.SP_FileDialogContentsView),
            (self.insert_group_btn, 'view-group', QStyle.SP_DirOpenIcon),
            (self.split_view_btn, 'view-split-left-right', QStyle.SP_TitleBarNormalButton),
            (bookmark_btn, 'user-bookmarks', QStyle.SP_DirIcon),
            (settings_btn, 'preferences-system', QStyle.SP_FileDialogInfoView),
            (self.ai_chat_btn, 'help-contents', QStyle.SP_MessageBoxInformation),
        )
        toolbar_style = (
            'QPushButton, QToolButton { background: transparent; border: 1px solid transparent; border-radius: 6px;'
            ' padding: 0; color: @titlebar-fg; }'
            'QPushButton:hover:!disabled, QToolButton:hover:!disabled { background: @toolbar-hover-bg; }'
            'QPushButton:pressed, QToolButton:pressed { background: @toolbar-active-bg; }'
            'QPushButton:checked, QToolButton:checked { background: @toolbar-checked-bg;'
            ' border-color: @toolbar-checked-border; }'
            'QPushButton:focus, QToolButton:focus { border-color: @focus-border; }'
        )
        icon_px = max(16, int(16 * self.dpi_scale))
        for button, theme, fallback in icons:
            button.setText('')
            button.setFixedSize(btn_size, btn_size)
            button.setFocusPolicy(Qt.NoFocus)
            _set_tool_icon(button, theme, fallback, icon_px)
            _theme.bind_style(button, toolbar_style)

        for button in (self.workspace_tools_button, self.file_tasks_button):
            spec = button.property('tabexIconSpec')
            _set_tool_icon(button, spec[0], QStyle.StandardPixmap(spec[1]), icon_px)
            button.setFocusPolicy(Qt.NoFocus)
            _theme.bind_style(button, toolbar_style)
            button.setAccessibleName(button.toolTip())
        # 仅图标与“图标+工具”两种形态都不画下拉箭头（Windows 11 命令栏风格），避免箭头压住文字
        _theme.bind_style(self.workspace_tools_button, toolbar_style + (
            'QToolButton { padding: 0px 8px; }'
            'QToolButton::menu-indicator { image: none; width: 0px; }'))
        self.bookmark_button = bookmark_btn
        self.settings_button = settings_btn
        for button in (self.cmd_button, self.powershell_button, self.git_bash_button,
                       self.git_log_button, self.git_commit_button):
            button.setProperty('pane_hint', button.toolTip())
        if getattr(self, '_use_native_titlebar', False):
            caption_row = QWidget()
            caption_row.setObjectName('tabexCaptionRow')
            caption_row.setAttribute(Qt.WA_TranslucentBackground)
            caption_row.setFixedHeight(titlebar_height)
            _theme.bind_style(caption_row, "QWidget#tabexCaptionRow { background: transparent; }")
            row_layout = QHBoxLayout(caption_row)
            row_layout.setContentsMargins(0, 0, 0, 0)
            row_layout.setSpacing(0)
            row_layout.addWidget(titlebar, 1)
            self.caption_button_space = QWidget(caption_row)
            self.caption_button_space.setObjectName('tabexCaptionButtonSpace')
            self.caption_button_space.setAttribute(Qt.WA_TranslucentBackground)
            _theme.bind_style(self.caption_button_space,
                              "QWidget#tabexCaptionButtonSpace { background: transparent; }")
            self.caption_button_space.setFixedWidth(int(160 * self.dpi_scale))
            row_layout.addWidget(self.caption_button_space)
            main_layout.addWidget(caption_row)
        else:
            main_layout.addWidget(titlebar)
