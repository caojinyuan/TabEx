"""主窗口标题栏与工具按钮的构建。"""

from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import QFrame, QHBoxLayout, QLabel, QMenu, QPushButton, QScrollArea, QToolButton, QWidget

from . import theme as _theme
from .constants import APP_VERSION
from .hotkeys import _toolbar_hotkey_tooltip
from .i18n import tr
from .title_shortcuts import TitleShortcutBar
from .widgets import _set_tool_icon


class TitlebarMixin:
    """由 MainWindow 继承；按钮外观统一由主题样式和图标决定。"""

    def create_custom_titlebar(self, main_layout):
        """创建版本、启动区和工具按钮的一行标题栏。"""
        # 根据DPI调整工具栏高度（多 1px 给底部分隔线）
        titlebar_height = int(32 * getattr(self, 'dpi_scale', 1.0)) + 1
        titlebar = QWidget()
        titlebar.setObjectName('tabexTitleBar')
        titlebar.setFixedHeight(titlebar_height)
        # Windows 11 下系统标题栏与工具栏同色（见 theme.apply_window_frame），合成 VS Code 式的标题区
        _theme.bind_style(titlebar, "* { background-color: @titlebar-bg; }"
                                    "QWidget#tabexTitleBar { border-bottom: 1px solid @titlebar-border; }")
        titlebar_layout = QHBoxLayout(titlebar)
        titlebar_layout.setContentsMargins(10, 0, 8, 0)
        titlebar_layout.setSpacing(2)
        self.title_label = QLabel(f"TabExplorer v{APP_VERSION}", titlebar)
        _theme.bind_style(self.title_label, "QLabel { color: @titlebar-fg; }")
        titlebar_layout.addWidget(self.title_label)
        self.titlebar_drag_space = QWidget(titlebar)
        self.titlebar_drag_space.setFixedWidth(int(12 * self.dpi_scale))
        titlebar_layout.addWidget(self.titlebar_drag_space)

        self.toolbar_scroll = QScrollArea(titlebar)
        self.toolbar_scroll.setFrameShape(QFrame.NoFrame)
        self.toolbar_scroll.setWidgetResizable(True)
        self.toolbar_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.toolbar_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.toolbar_scroll.setMinimumWidth(0)
        tools = self.titlebar_tools = QWidget()
        tools_layout = QHBoxLayout(tools)
        tools_layout.setContentsMargins(0, 0, 0, 0)
        tools_layout.setSpacing(2)
        tools_layout.addStretch(1)
        self.toolbar_scroll.setWidget(tools)
        self.toolbar_scroll_left = QToolButton(titlebar)
        self.toolbar_scroll_right = QToolButton(titlebar)
        for button, arrow, tip in ((self.toolbar_scroll_left, Qt.LeftArrow, tr('向左滚动工具栏')),
                                   (self.toolbar_scroll_right, Qt.RightArrow, tr('向右滚动工具栏'))):
            button.setArrowType(arrow)
            button.setToolTip(tip)
            button.setAccessibleName(tip)
            button.setFixedSize(int(20 * self.dpi_scale), titlebar_height - 1)
            button.hide()
        scrollbar = self.toolbar_scroll.horizontalScrollBar()
        self.toolbar_scroll_left.clicked.connect(
            lambda: scrollbar.setValue(scrollbar.value() - max(1, scrollbar.pageStep())))
        self.toolbar_scroll_right.clicked.connect(
            lambda: scrollbar.setValue(scrollbar.value() + max(1, scrollbar.pageStep())))
        scrollbar.rangeChanged.connect(lambda low, high: (
            self.toolbar_scroll_left.setVisible(high > low),
            self.toolbar_scroll_right.setVisible(high > low)))
        titlebar_layout.addWidget(self.toolbar_scroll_left)
        titlebar_layout.addWidget(self.toolbar_scroll, 1)
        titlebar_layout.addWidget(self.toolbar_scroll_right)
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
        self.git_log_button.clicked.connect(self.open_tortoisegit_log_current_tab)
        titlebar_layout.addWidget(self.git_log_button)
        
        # Git Commit 按钮
        self.git_commit_button = QPushButton("📤")
        self.git_commit_button.setToolTip(tr("打开 TortoiseGit 提交窗口"))
        self.git_commit_button.setFixedSize(btn_size, btn_size)
        self.git_commit_button.clicked.connect(self.open_tortoisegit_commit_current_tab)
        titlebar_layout.addWidget(self.git_commit_button)

        # Git 与终端/工具按钮组之间的分隔线
        self.git_tools_separator = QFrame()
        self.git_tools_separator.setFrameShape(QFrame.VLine)
        self.git_tools_separator.setFrameShadow(QFrame.Plain)
        _theme.bind_style(self.git_tools_separator, "background-color: @chrome-border; max-width: 1px;")
        self.git_tools_separator.setFixedWidth(1)
        self.git_tools_separator.setFixedHeight(int(20 * getattr(self, 'dpi_scale', 1.0)))
        titlebar_layout.addWidget(self.git_tools_separator)

        # 终端/工具按钮组（位于 Git 按钮右侧）
        self.cmd_button = QPushButton("CMD")
        self.cmd_button.setToolTip(tr("在当前标签页路径打开 cmd"))
        self.cmd_button.setFixedSize(btn_size, btn_size)
        self.cmd_button.clicked.connect(self.open_cmd_current_tab)
        titlebar_layout.addWidget(self.cmd_button)

        self.powershell_button = QPushButton("PS")
        self.powershell_button.setToolTip(tr("在当前标签页路径打开 PowerShell"))
        self.powershell_button.setFixedSize(btn_size, btn_size)
        self.powershell_button.clicked.connect(self.open_powershell_current_tab)
        titlebar_layout.addWidget(self.powershell_button)

        self.git_bash_button = QPushButton("GB")
        self.git_bash_button.setToolTip(tr("在当前标签页路径打开 Git Bash"))
        self.git_bash_button.setFixedSize(btn_size, btn_size)
        self.git_bash_button.clicked.connect(self.open_git_bash_current_tab)
        titlebar_layout.addWidget(self.git_bash_button)

        self.calculator_button = QPushButton("CAL")
        self.calculator_button.setToolTip(tr("打开计算器"))
        self.calculator_button.setFixedSize(btn_size, btn_size)
        self.calculator_button.clicked.connect(self.open_calculator)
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
        self.back_button.clicked.connect(self.go_back_current_tab)
        self.back_button.setEnabled(False)
        titlebar_layout.addWidget(self.back_button)
        
        # 前进按钮
        self.forward_button = QPushButton("▶")
        self.forward_button.setToolTip(_toolbar_hotkey_tooltip(self, 'forward_button'))
        self.forward_button.setFixedSize(btn_size, btn_size)
        self.forward_button.clicked.connect(self.go_forward_current_tab)
        self.forward_button.setEnabled(False)
        titlebar_layout.addWidget(self.forward_button)
        
        # 新建标签页按钮
        self.add_tab_button = QPushButton("+")
        self.add_tab_button.setToolTip(_toolbar_hotkey_tooltip(self, 'add_tab_button'))
        self.add_tab_button.setFixedSize(btn_size, btn_size)
        self.add_tab_button.clicked.connect(self.add_new_tab)
        titlebar_layout.addWidget(self.add_tab_button)
        
        # 恢复标签页按钮
        self.reopen_tab_button = QPushButton("↺")
        self.reopen_tab_button.setToolTip(_toolbar_hotkey_tooltip(self, 'reopen_tab_button'))
        self.reopen_tab_button.setFixedSize(btn_size, btn_size)
        self.reopen_tab_button.clicked.connect(self.reopen_closed_tab)
        self.reopen_tab_button.setEnabled(False)
        titlebar_layout.addWidget(self.reopen_tab_button)

        from PyQt5.QtWidgets import QStyle
        self.tab_list_button = QToolButton(self)
        self.tab_list_button.setToolTip(tr('查找标签'))
        self.tab_list_button.setFixedSize(btn_size, btn_size)
        _set_tool_icon(self.tab_list_button, 'view-list-details', QStyle.SP_FileDialogListView)
        self.tab_list_button.clicked.connect(self.show_tab_list)
        titlebar_layout.addWidget(self.tab_list_button)
        
        # 搜索按钮
        self.search_button = QPushButton("⌕")
        self.search_button.setToolTip(_toolbar_hotkey_tooltip(self, 'search_button'))
        self.search_button.setFixedSize(btn_size, btn_size)
        self.search_button.clicked.connect(self.show_search_dialog)
        titlebar_layout.addWidget(self.search_button)

        self.workspace_tools_button = QToolButton(self)
        self.workspace_tools_button.setText(tr("工具"))
        self.workspace_tools_button.setToolTip(tr("工作区与文件工具"))
        _set_tool_icon(self.workspace_tools_button, 'workspace-tools', QStyle.SP_FileDialogDetailedView)
        self.workspace_tools_button.setFixedSize(btn_size, btn_size)
        self.workspace_tools_button.setPopupMode(QToolButton.InstantPopup)
        tools_menu = QMenu(self.workspace_tools_button)
        _theme.bind_style(tools_menu, _theme.GLOBAL_CSS)
        self._populate_workspace_tools_menu(tools_menu)
        self.workspace_tools_menu = tools_menu
        self.workspace_tools_button.setMenu(tools_menu)
        tools_menu.setToolTipsVisible(True)
        tools_menu.aboutToShow.connect(lambda: self._refresh_context_actions())
        titlebar_layout.addWidget(self.workspace_tools_button)

        self.file_tasks_button = QToolButton(self)
        self.file_tasks_button.setFixedSize(int(64 * self.dpi_scale), btn_size)
        self.file_tasks_button.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.file_tasks_button.clicked.connect(self.show_file_tasks)
        titlebar_layout.addWidget(self.file_tasks_button)
        self._update_task_indicator()

        # 插入分组按钮
        self.insert_group_btn = QPushButton("☰")
        self.insert_group_btn.setToolTip(_toolbar_hotkey_tooltip(self, 'insert_group_btn'))
        self.insert_group_btn.setFixedSize(btn_size, btn_size)
        self.insert_group_btn.clicked.connect(self.insert_tab_group_marker)
        titlebar_layout.addWidget(self.insert_group_btn)
        
        # 分屏对比按钮（切换右侧第二个独立浏览面板）
        self.split_view_btn = QPushButton("◫")
        self.split_view_btn.setToolTip(_toolbar_hotkey_tooltip(self, 'split_view_btn'))
        self.split_view_btn.setFixedSize(btn_size, btn_size)
        self.split_view_btn.setCheckable(True)
        self.split_view_btn.clicked.connect(self.toggle_split_view)
        titlebar_layout.addWidget(self.split_view_btn)
        
        # 书签管理按钮
        bookmark_btn = QPushButton("★")
        bookmark_btn.setToolTip(tr("书签管理"))
        bookmark_btn.clicked.connect(self.show_bookmark_manager_dialog)
        titlebar_layout.addWidget(bookmark_btn)
        
        # 设置按钮
        settings_btn = QPushButton("⚙")
        settings_btn.setToolTip(tr("设置"))
        settings_btn.clicked.connect(self.show_settings_menu)
        titlebar_layout.addWidget(settings_btn)

        # AI 助手面板切换按钮
        self.ai_chat_btn = QPushButton("🤖")
        self.ai_chat_btn.setToolTip(tr("AI 助手面板"))
        self.ai_chat_btn.setCheckable(True)
        self.ai_chat_btn.clicked.connect(self.toggle_chat_panel)
        # 初始化时同步按钮状态
        chat_config = self.config.get("ai_chat", {})
        panel_visible = chat_config.get("panel_visible", False)
        ai_enabled = chat_config.get("enabled", True)
        self.ai_chat_btn.setChecked(panel_visible)
        self.ai_chat_btn.setVisible(ai_enabled)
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
            'QPushButton, QToolButton { background: transparent; border: 1px solid transparent; border-radius: 4px;'
            ' padding: 0; color: @titlebar-fg; }'
            'QPushButton:hover:!disabled, QToolButton:hover:!disabled { background: @toolbar-hover-bg; }'
            'QPushButton:pressed, QToolButton:pressed { background: @toolbar-active-bg; }'
            'QPushButton:checked, QToolButton:checked { background: @toolbar-checked-bg;'
            ' border-color: @toolbar-checked-border; }'
            'QPushButton:focus, QToolButton:focus { border-color: @focus-border; }'
        )
        for button in (self.toolbar_scroll_left, self.toolbar_scroll_right):
            _theme.bind_style(button, toolbar_style)
        icon_px = max(16, int(16 * self.dpi_scale))
        for button, theme, fallback in icons:
            button.setText('')
            button.setFixedSize(btn_size, btn_size)
            button.setFocusPolicy(Qt.NoFocus)
            _set_tool_icon(button, theme, fallback, icon_px)
            _theme.bind_style(button, toolbar_style)
        for button in (self.workspace_tools_button, self.file_tasks_button, self.tab_list_button):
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
