"""设置窗口。"""

import os
import sys

from PyQt5.QtCore import QEvent, Qt, QThread, QTimer, pyqtSignal
from PyQt5.QtWidgets import QCheckBox, QDialog, QLabel, QPushButton, QVBoxLayout

from . import theme as _theme
from .constants import APP_VERSION, ENABLE_AI_MCP
from .paths import get_app_base_dir
from .i18n import _set_app_language, tr
from .debuglog import set_debug_mode, set_explorer_monitor_debug
from .system import create_http_session, normalize_terminal_tool_name
from .hotkeys import (
    _format_hotkey, _hotkey_bindings, HOTKEY_COMMANDS, _parse_hotkey, _validate_hotkey_bindings,
)
from .widgets import show_toast
from .updates import UPDATE_RELEASES_PAGE


class OptionalComponentWorker(QThread):
    progress = pyqtSignal(str, str)  # component id, status
    completed = pyqtSignal(str, bool, str)  # component id, success, error

    def __init__(self, component_id, parent=None, uninstall=False):
        super().__init__(parent)
        self.component_id = component_id
        self.uninstall = uninstall

    def run(self):
        from .optional_components import install_component, remove_component
        try:
            operation = remove_component if self.uninstall else install_component
            operation(
                self.component_id,
                lambda message: self.progress.emit(self.component_id, message),
            )
        except Exception as error:
            self.completed.emit(self.component_id, False, str(error) or type(error).__name__)
        else:
            self.completed.emit(self.component_id, True, '')


def parse_model_names(payload):
    """从 /models 响应中提取去重后的模型/Agent 名称。"""
    entries = payload.get("data", []) if isinstance(payload, dict) else payload
    names = []
    for entry in entries if isinstance(entries, list) else []:
        if isinstance(entry, str):
            name = entry
        elif isinstance(entry, dict):
            name = entry.get("id") or entry.get("name")
        else:
            name = None
        if name and str(name) not in names:
            names.append(str(name))
    return names


class ModelListWorker(QThread):
    """后台读取模型列表，网络慢或不通时设置窗口仍可操作。"""
    completed = pyqtSignal(object, str)  # names, error

    def __init__(self, api_url, api_key, allow_insecure, parent=None):
        super().__init__(parent)
        self.api_url = api_url
        self.api_key = api_key
        self.allow_insecure = allow_insecure

    def run(self):
        import requests
        names, error = [], ''
        try:
            headers = {"Authorization": f"Bearer {self.api_key}"} if self.api_key else {}
            with create_http_session(self.allow_insecure) as session:
                response = session.get(self.api_url + "/models", headers=headers, timeout=8)
                response.raise_for_status()
                names = parse_model_names(response.json())
        except requests.exceptions.SSLError as exc:
            error = tr("证书校验失败（内网自签名服务可勾选“允许不受信任的 HTTPS 证书”）: {}").format(exc)
        except Exception as exc:
            error = str(exc) or type(exc).__name__
        if not self.isInterruptionRequested():
            self.completed.emit(names, error)


class SettingsDialog(QDialog):

    def __init__(self, config, parent=None):
        from PyQt5.QtWidgets import QLabel, QGroupBox, QComboBox, QHBoxLayout, QVBoxLayout, QCheckBox, QSpinBox
        super().__init__(parent)
        self.setWindowTitle(tr("设置"))
        # 设置为不可调边框的对话框
        self.setWindowFlags(Qt.Dialog | Qt.WindowTitleHint | Qt.WindowCloseButtonHint)
        self.setMinimumWidth(580)
        self.resize(780, 620)
        _theme.bind_style(self, _theme.DIALOG_CSS)
        main_layout = QHBoxLayout(self)
        main_layout.setContentsMargins(18, 16, 18, 16)
        main_layout.setSpacing(12)

        from PyQt5.QtWidgets import QFrame, QGridLayout, QScrollArea, QTabWidget, QWidget
        self.settings_tabs = QTabWidget(self)
        self._component_workers = {}

        general_page = QWidget()
        general_layout = QVBoxLayout(general_page)
        general_layout.setContentsMargins(14, 12, 14, 12)
        general_layout.setSpacing(10)
        general_scroll = QScrollArea()
        general_scroll.setFrameShape(QFrame.NoFrame)
        general_scroll.setWidgetResizable(True)
        general_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        general_scroll.setWidget(general_page)

        input_page = QWidget()
        input_layout = QVBoxLayout(input_page)
        input_layout.setContentsMargins(14, 12, 14, 12)
        input_layout.setSpacing(10)

        tools_page = QWidget()
        tools_page_layout = QVBoxLayout(tools_page)
        tools_page_layout.setContentsMargins(14, 12, 14, 12)
        tools_page_layout.setSpacing(10)

        advanced_page = QWidget()
        advanced_layout = QVBoxLayout(advanced_page)
        advanced_layout.setContentsMargins(14, 12, 14, 12)
        advanced_layout.setSpacing(10)

        # 卡片内统一紧凑留白；控件样式交给 DIALOG_CSS 统一托管
        def compact_groupbox(groupbox):
            lay = groupbox.layout()
            if lay:
                lay.setContentsMargins(14, 12, 14, 12)
                lay.setSpacing(8)

        def compact_widget(_widget):
            pass

        # 外观与语言设置组
        appearance_group = QGroupBox(tr("外观与语言"))
        appearance_grid = QGridLayout()
        appearance_grid.setHorizontalSpacing(12)
        appearance_grid.setVerticalSpacing(8)

        appearance_grid.addWidget(QLabel(tr("语言 / Language:")), 0, 0)
        self.lang_combo = QComboBox(self)
        self.lang_combo.addItem("中文", "zh")
        self.lang_combo.addItem("English", "en")
        current_lang = config.get("language", "zh")
        self.lang_combo.setCurrentIndex(0 if current_lang == "zh" else 1)
        self.lang_combo.setMinimumWidth(140)
        appearance_grid.addWidget(self.lang_combo, 0, 1)

        appearance_grid.addWidget(QLabel(tr("主题:")), 0, 2)
        self.theme_combo = QComboBox(self)
        previous_group = None
        for theme_id, label, group in _theme.theme_choices():
            if previous_group is not None and group != previous_group:
                self.theme_combo.insertSeparator(self.theme_combo.count())
            self.theme_combo.addItem(label, theme_id)
            previous_group = group
        self.theme_combo.setCurrentIndex(
            max(0, self.theme_combo.findData(_theme.normalize_mode(config.get("theme", "system")))))
        self.theme_combo.setToolTip(tr("跟随系统：随 Windows “应用模式”的浅色/深色设置自动切换"))
        self.theme_combo.setMinimumWidth(170)
        appearance_grid.addWidget(self.theme_combo, 0, 3)

        appearance_grid.addWidget(QLabel(tr("路径栏拷贝分隔符:")), 1, 0)
        self.path_separator_combo = QComboBox(self)
        self.path_separator_combo.addItem("/", "/")
        self.path_separator_combo.addItem("\\", "\\")
        sep = config.get("breadcrumb_copy_separator", "/")
        idx = 0 if sep == "/" else 1
        self.path_separator_combo.setCurrentIndex(idx)
        self.path_separator_combo.setToolTip(tr("设置从路径栏拷贝时使用的分隔符"))
        self.path_separator_combo.setMinimumWidth(140)
        appearance_grid.addWidget(self.path_separator_combo, 1, 1)
        appearance_grid.setColumnStretch(4, 1)
        appearance_group.setLayout(appearance_grid)
        compact_groupbox(appearance_group)
        general_layout.addWidget(appearance_group)

        # Explorer监听与系统设置组
        monitor_group = QGroupBox(tr("启动与系统"))
        monitor_layout = QVBoxLayout()
        self.auto_startup_cb = QCheckBox(tr("开机自动启动 TabEx"), self)
        self.auto_startup_cb.setChecked(self._is_auto_startup_enabled())
        self.auto_startup_cb.setToolTip(tr("在 Windows 启动时自动运行 TabEx.exe"))
        monitor_layout.addWidget(self.auto_startup_cb)
        stale_target = self._startup_target_mismatch()
        if stale_target:
            startup_hint = QLabel(tr("开机启动目前指向 {}，保持勾选并点击“确定”将改为当前程序。").format(stale_target))
            startup_hint.setWordWrap(True)
            _theme.bind_style(
                startup_hint,
                "QLabel { color: @fg; background: @editor-bg; border: 1px solid @chrome-border;"
                " border-left: 3px solid #D97706; border-radius: 9px; padding: 7px 10px; }"
            )
            monitor_layout.addWidget(startup_hint)
        self.monitor_cb = QCheckBox(tr("监听新Explorer窗口"), self)
        self.monitor_cb.setChecked(config.get("enable_explorer_monitor", True))
        monitor_layout.addWidget(self.monitor_cb)
        # 顶部 CPU/内存占用显示
        self.resource_usage_cb = QCheckBox(tr("顶部显示 CPU/内存占用"), self)
        self.resource_usage_cb.setChecked(config.get("show_resource_usage_in_statusbar", False))
        self.resource_usage_cb.setToolTip(tr("悬停左上角的处理器图标查看 CPU 和内存，每 2 秒刷新；点击查看进程详情。"))
        monitor_layout.addWidget(self.resource_usage_cb)
        # 数值参数对齐网格
        monitor_grid = QGridLayout()
        monitor_grid.setHorizontalSpacing(10)
        monitor_grid.setVerticalSpacing(8)
        monitor_grid.addWidget(QLabel(tr("监听间隔（秒）:")), 0, 0)
        from PyQt5.QtWidgets import QDoubleSpinBox
        self.interval_spinbox = QDoubleSpinBox()
        self.interval_spinbox.setRange(0.5, 10.0)
        self.interval_spinbox.setSingleStep(0.5)
        self.interval_spinbox.setMinimumWidth(92)
        self.interval_spinbox.setValue(config.get("explorer_monitor_interval", 2.0))
        self.interval_spinbox.setToolTip(tr("系统窗口事件不可用时的轮询间隔；事件可用时新窗口即时嵌入，并至少每 10 秒兜底扫描一次"))
        monitor_grid.addWidget(self.interval_spinbox, 0, 1)
        hint_lbl = QLabel(tr("（推荐: 2.0秒）"))
        _theme.bind_style(hint_lbl, "QLabel { color: @fg-muted; }")
        monitor_grid.addWidget(hint_lbl, 0, 2)

        from PyQt5.QtWidgets import QSpinBox
        self.screenshot_retention_spin = QSpinBox(self)
        self.screenshot_retention_spin.setRange(0, 36500)
        self.screenshot_retention_spin.setMinimumWidth(92)
        self.screenshot_retention_spin.setSpecialValueText(tr("不自动删除"))
        self.screenshot_retention_spin.setValue(config.get("screenshot_history_retention_days", 3))
        self.screenshot_retention_spin.setToolTip(tr("按文件修改时间清理过期截图；0 表示不自动删除。清理后无法撤销。"))
        monitor_grid.setColumnStretch(3, 1)
        monitor_layout.addLayout(monitor_grid)
        monitor_group.setLayout(monitor_layout)
        compact_groupbox(monitor_group)
        general_layout.addWidget(monitor_group)

        # 调试设置组
        debug_group = QGroupBox(tr("调试设置"))
        debug_layout = QVBoxLayout()
        self.debug_mode_cb = QCheckBox(tr("启用调试记录（日志与诊断）"), self)
        self.debug_mode_cb.setChecked(config.get("debug_mode", False))
        self.debug_mode_cb.setToolTip(
            tr("默认关闭。启用后会输出调试日志、记录诊断事件并定期采集快照，可能增加资源占用。"))
        debug_layout.addWidget(self.debug_mode_cb)
        self.explorer_monitor_debug_cb = QCheckBox(tr("启用 Explorer Monitor 调试记录"), self)
        self.explorer_monitor_debug_cb.setChecked(config.get("explorer_monitor_debug", False))
        self.explorer_monitor_debug_cb.setToolTip(tr("单独控制 Explorer Monitor 的日志输出（需要先启用调试记录）"))
        debug_layout.addWidget(self.explorer_monitor_debug_cb)

        debug_group.setLayout(debug_layout)
        compact_groupbox(debug_group)

        # 文件操作与截图组：并发数、默认限速和截图历史保留天数
        fileops_group = QGroupBox(tr("文件操作"))
        fileops_grid = QGridLayout()
        fileops_grid.setHorizontalSpacing(10)
        fileops_grid.setVerticalSpacing(8)
        fileops_grid.addWidget(QLabel(tr("文件操作并发数（0=自动）:")), 0, 0)
        self.file_op_workers_spin = QSpinBox(self)
        self.file_op_workers_spin.setRange(0, 16)
        self.file_op_workers_spin.setSingleStep(1)
        self.file_op_workers_spin.setMinimumWidth(92)
        self.file_op_workers_spin.setSpecialValueText(tr("自动"))
        self.file_op_workers_spin.setValue(int(config.get("file_op_max_workers", 0) or 0))
        self.file_op_workers_spin.setToolTip(tr("后台复制/删除的并发文件任务数。0=自动，建议机械盘 2-4，SSD 4-8"))
        fileops_grid.addWidget(self.file_op_workers_spin, 0, 1)
        from PyQt5.QtWidgets import QComboBox as _QComboBox
        fileops_grid.addWidget(QLabel(tr("复制 / 移动限速:")), 1, 0)
        self.speed_limit_combo = _QComboBox(self)
        for text, value in ((tr("不限"), 0), ('1 MB/s', 1 << 20), ('5 MB/s', 5 << 20), ('10 MB/s', 10 << 20),
                            ('20 MB/s', 20 << 20), ('50 MB/s', 50 << 20), ('100 MB/s', 100 << 20)):
            self.speed_limit_combo.addItem(text, value)
        index = self.speed_limit_combo.findData(int(config.get("file_op_speed_limit", 0) or 0))
        self.speed_limit_combo.setCurrentIndex(max(0, index))
        self.speed_limit_combo.setToolTip(tr("限制所有复制/移动任务的总写入速度，立即生效"))
        fileops_grid.addWidget(self.speed_limit_combo, 1, 1)
        screenshot_group = QGroupBox(tr('截图'))
        screenshot_grid = QGridLayout(screenshot_group)
        screenshot_grid.addWidget(QLabel(tr('截图历史保存天数:')), 0, 0)
        screenshot_grid.addWidget(self.screenshot_retention_spin, 0, 1)
        screenshot_grid.setColumnStretch(2, 1)
        compact_groupbox(screenshot_group)
        fileops_grid.setColumnStretch(2, 1)
        fileops_group.setLayout(fileops_grid)
        compact_groupbox(fileops_group)
        worktime_group = QGroupBox(tr('工时记录'))
        worktime_layout = QVBoxLayout(worktime_group)
        self.worktime_cb = QCheckBox(tr('启用工时记录'), self)
        self.worktime_cb.setChecked(bool(config.get('enable_worktime', True)))
        self.worktime_cb.setToolTip(tr('关闭后隐藏标题栏和菜单中的工时入口，并停止后台记录；已有记录会保留。'))
        worktime_layout.addWidget(self.worktime_cb)
        compact_groupbox(worktime_group)
        other_page = QWidget()
        other_layout = QVBoxLayout(other_page)
        other_layout.setContentsMargins(14, 12, 14, 12)
        other_layout.setSpacing(10)
        other_layout.addWidget(fileops_group)
        other_layout.addWidget(screenshot_group)
        other_layout.addWidget(worktime_group)
        other_layout.addStretch(1)
        advanced_layout.addWidget(debug_group)

        # 标签页设置组
        tabs_group = QGroupBox(tr("标签页设置"))
        tabs_layout = QVBoxLayout()
        self.cache_tabs_cb = QCheckBox(tr("关闭时缓存当前标签页，下次启动时恢复"), self)
        self.cache_tabs_cb.setChecked(config.get("enable_cache_tabs", True))
        self.cache_tabs_cb.setToolTip(tr("关闭软件时保存非固定标签，下次启动时自动恢复（不包括固定标签）"))
        tabs_layout.addWidget(self.cache_tabs_cb)
        self.multi_row_tabs_cb = QCheckBox(tr("标签页自动换行显示"), self)
        self.multi_row_tabs_cb.setChecked(config.get("multi_row_tabs", False))
        tabs_layout.addWidget(self.multi_row_tabs_cb)
        self.show_tab_group_markers_cb = QCheckBox(tr("显示标签分组标记（颜色）"), self)
        self.show_tab_group_markers_cb.setChecked(config.get("show_tab_group_markers", True))
        self.show_tab_group_markers_cb.setToolTip(
            tr("在标签页上显示分组颜色，关闭后仅保留分组逻辑不显示颜色")
        )
        tabs_layout.addWidget(self.show_tab_group_markers_cb)
        self.background_warmup_cb = QCheckBox(tr("空闲时预热未打开的标签视图（实验）"), self)
        self.background_warmup_cb.setChecked(bool(config.get("background_warmup", False)))
        self.background_warmup_cb.setToolTip(
            tr("仅在你没有操作、系统空闲且可用内存充足时，依次预热所有符合条件的本地标签视图。"
               "资源不足时会暂停，条件恢复后继续；Shell 导航可能短暂占用界面线程。默认关闭，效果因机器而异。")
        )
        tabs_layout.addWidget(self.background_warmup_cb)
        hibernate_layout = QHBoxLayout()
        hibernate_layout.setSpacing(10)
        hibernate_layout.addWidget(QLabel(tr("后台标签休眠（分钟，0=关闭）:")))
        self.tab_hibernate_spin = QSpinBox()
        self.tab_hibernate_spin.setRange(0, 1440)
        self.tab_hibernate_spin.setMinimumWidth(92)
        self.tab_hibernate_spin.setValue(int(config.get("tab_hibernate_minutes", 30) or 0))
        self.tab_hibernate_spin.setToolTip(tr("休眠后释放文件视图，切回时尝试恢复选中项、焦点和滚动位置。"))
        hibernate_layout.addWidget(self.tab_hibernate_spin)
        hibernate_layout.addStretch(1)
        tabs_layout.addLayout(hibernate_layout)
        tabs_group.setLayout(tabs_layout)
        compact_groupbox(tabs_group)
        browsing_page = QWidget()
        browsing_layout = QVBoxLayout(browsing_page)
        browsing_layout.addWidget(tabs_group)
        browsing_layout.addStretch(1)

        # 鼠标手势设置组
        gesture_group = QGroupBox(tr("鼠标手势设置"))
        gesture_layout = QVBoxLayout()
        self.mouse_gestures_cb = QCheckBox(tr("启用鼠标手势（按住右键画线）"), self)
        self.mouse_gestures_cb.setChecked(config.get("enable_mouse_gestures", True))
        self.mouse_gestures_cb.setToolTip(tr("在文件区域按住鼠标右键画线即可触发导航操作；关闭后右键恢复为普通右键菜单"))
        gesture_layout.addWidget(self.mouse_gestures_cb)
        gesture_help = QLabel(
            tr("← 向左：后退\n→ 向右：前进\n↓ 向下：关闭当前标签页\n↑ 向上：打开新标签页\n↑↓ 上下：刷新\n↓↑ 下上：返回上级目录\n↓→ 下右：恢复关闭的标签页")
        )
        _theme.bind_style(
            gesture_help,
            "QLabel { color: @fg-muted; background: @editor-bg; border: 1px solid @chrome-border;"
            " padding: 10px 12px; border-radius: 10px; }"
        )
        gesture_layout.addWidget(gesture_help)
        gesture_group.setLayout(gesture_layout)
        compact_groupbox(gesture_group)
        input_layout.addWidget(gesture_group)

        # Git 工具设置组
        git_group = QGroupBox(tr("终端与 Git"))
        git_layout = QVBoxLayout()
        self.tortoisegit_buttons_cb = QCheckBox(tr("显示 TortoiseGit 快捷按钮（标题栏）"), self)
        self.tortoisegit_buttons_cb.setChecked(config.get("enable_tortoisegit_buttons", False))
        self.tortoisegit_buttons_cb.setToolTip(tr("在标题栏显示 Git Log 和 Git Commit 快捷按钮"))
        git_layout.addWidget(self.tortoisegit_buttons_cb)

        terminal_pref_layout = QHBoxLayout()
        terminal_pref_layout.setSpacing(10)
        terminal_pref_layout.addWidget(QLabel(tr("默认终端:")))
        self.preferred_terminal_combo = QComboBox(self)
        self.preferred_terminal_combo.addItem("CMD", "cmd")
        self.preferred_terminal_combo.addItem("PowerShell", "powershell")
        self.preferred_terminal_combo.addItem("Git Bash", "git-bash")
        preferred_terminal = normalize_terminal_tool_name(config.get("preferred_terminal_tool", "cmd"))
        terminal_idx = max(0, self.preferred_terminal_combo.findData(preferred_terminal))
        self.preferred_terminal_combo.setCurrentIndex(terminal_idx)
        self.preferred_terminal_combo.setMinimumWidth(140)
        self.preferred_terminal_combo.setToolTip(tr("路径栏输入 terminal 或 term 时使用的默认终端"))
        terminal_pref_layout.addWidget(self.preferred_terminal_combo)
        terminal_pref_layout.addStretch(1)
        git_layout.addLayout(terminal_pref_layout)
        git_group.setLayout(git_layout)
        compact_groupbox(git_group)
        tools_page_layout.addWidget(git_group)

        # 快捷方式设置组
        shortcuts_group = QGroupBox(tr("快捷方式设置"))
        shortcuts_layout = QVBoxLayout()
        self.title_shortcuts_cb = QCheckBox(tr("启用标题栏启动区（可拖拽应用、快捷方式或脚本并点击启动）"), self)
        self.title_shortcuts_cb.setChecked(config.get("enable_title_shortcuts", True))
        self.title_shortcuts_cb.setToolTip(tr("拖拽应用、快捷方式或脚本到标题栏 Git 左侧区域，后续可一键启动"))
        shortcuts_layout.addWidget(self.title_shortcuts_cb)
        from .context_tools import configured_tools
        try:
            self.external_tools = configured_tools(config)
            self._external_tools_error = ''
        except ValueError as error:
            self.external_tools = None
            self._external_tools_error = str(error)
        external_tools_row = QHBoxLayout()
        external_tools_button = QPushButton(tr("配置外部工具..."), self)
        external_tools_button.clicked.connect(self.edit_external_tools)
        external_tools_row.addWidget(external_tools_button)
        external_tools_row.addStretch(1)
        shortcuts_layout.addLayout(external_tools_row)
        shortcuts_group.setLayout(shortcuts_layout)
        compact_groupbox(shortcuts_group)
        tools_page_layout.addWidget(shortcuts_group)

        components_group = QGroupBox(tr("可选功能组件"))
        components_layout = QVBoxLayout()
        components_layout.setSpacing(6)
        components_help = QLabel(tr(
            "按需安装离线 OCR 或 PDF / Office 预览组件。组件安装后需要重启 TabEx；"
            "打包版存放在 EXE 同级的 TabEx_components 目录；源码模式卸载会修改当前 Python 环境，保留可能共用的依赖。"
        ))
        components_help.setWordWrap(True)
        components_layout.addWidget(components_help)
        self._component_status_labels = {}
        self._component_buttons = {}
        from .optional_components import (
            COMPONENTS, component_error, component_installed, component_removal_pending,
        )
        feature_config = config.get('optional_components', {})
        if not isinstance(feature_config, dict):
            feature_config = {}
        self.optional_component_checkboxes = {}
        for component_id, component in COMPONENTS.items():
            row = QHBoxLayout()
            checkbox = QCheckBox(tr("启用 {}").format(tr(component['name'])), self)
            status = QLabel(self)
            pending_removal = getattr(sys, 'frozen', False) and component_removal_pending(component_id)
            installed = component_installed(component_id)
            checkbox.setEnabled(not pending_removal)
            checkbox.setChecked(bool(feature_config.get(component_id, False)) and installed)
            error = component_error(component_id)
            if pending_removal and error:
                status.setText(tr("卸载未完成：{}").format(error))
            elif pending_removal:
                status.setText(tr("重启后卸载"))
            elif error:
                status.setText(tr("组件加载警告：{}").format(error))
            else:
                status.setText(tr("已安装") if installed else tr("未安装"))
            button = QPushButton(
                    tr("卸载") if installed else tr("下载并安装"),
                self,
            )
            button.setEnabled(not pending_removal)
            button.clicked.connect(
                lambda _checked=False, key=component_id: self._manage_optional_component(key)
            )
            checkbox.toggled.connect(
                lambda checked, key=component_id: self._optional_component_toggled(key, checked)
            )
            row.addWidget(checkbox, 1)
            row.addWidget(status)
            row.addWidget(button)
            components_layout.addLayout(row)
            self.optional_component_checkboxes[component_id] = checkbox
            self._component_status_labels[component_id] = status
            self._component_buttons[component_id] = button
        components_group.setLayout(components_layout)
        compact_groupbox(components_group)
        tools_page_layout.addWidget(components_group)

        # 快捷键设置组
        hotkey_group = self._create_hotkey_group(config, compact_widget)
        compact_groupbox(hotkey_group)
        # 手势与快捷键页放快捷键设置组
        input_layout.addWidget(hotkey_group)

        self._add_update_group(config, general_layout, compact_groupbox)
        general_layout.addStretch(1)
        input_layout.addStretch(1)
        tools_page_layout.addStretch(1)
        advanced_layout.addStretch(1)

        self.settings_tabs.addTab(general_scroll, tr("常规"))
        self.settings_tabs.addTab(browsing_page, tr('浏览与恢复'))
        self.settings_tabs.addTab(input_page, tr("手势与快捷键"))
        self.settings_tabs.addTab(tools_page, tr("工具集成"))
        if ENABLE_AI_MCP:
            self._add_assistant_pages(config, compact_groupbox)
        self.settings_tabs.addTab(other_page, tr('其它'))
        self.settings_tabs.addTab(advanced_page, tr('关于与诊断'))
        self._finish_layout(main_layout)

    def _add_assistant_pages(self, config, compact_groupbox):
        from PyQt5.QtWidgets import QGroupBox, QHBoxLayout, QWidget
        self.ai_page = QWidget()
        self.mcp_page = QWidget()
        ai_page_layout = QVBoxLayout(self.ai_page)
        mcp_page_layout = QVBoxLayout(self.mcp_page)
        for layout in (ai_page_layout, mcp_page_layout):
            layout.setContentsMargins(14, 12, 14, 12)
            layout.setSpacing(10)

        ai_group = QGroupBox(tr("AI 助手设置"))
        ai_layout = QVBoxLayout()
        ai_layout.setSpacing(6)
        from PyQt5.QtWidgets import QLineEdit, QComboBox as _CB2
        # 启用 AI 助手开关
        self.ai_enabled_cb = QCheckBox(tr("启用 AI 助手（显示标题栏机器人按钮🤖）"))
        self.ai_enabled_cb.setChecked(config.get("ai_chat", {}).get("enabled", True))
        ai_layout.addWidget(self.ai_enabled_cb)

        # ── 免费服务商预设 ──────────────────────────────────────────────────────
        # 格式: (显示名称, api_url, 默认model, 获取Key说明, VIO Agent 模式)
        _AI_PRESETS = [
            (tr("── 请选择预设服务商 ──"), "", "", "", False),
            (tr("Groq（免费·极速·推荐）"),
             "https://api.groq.com/openai/v1",
             "llama-3.3-70b-versatile",
             tr("免费注册获取Key: https://console.groq.com/keys"), False),
            (tr("SiliconFlow 硅基流动（免费额度·国内快）"),
             "https://api.siliconflow.cn/v1",
             "Qwen/Qwen2.5-7B-Instruct",
             tr("免费注册获取Key: https://cloud.siliconflow.cn"), False),
            (tr("DeepSeek（注册送额度·中文强）"),
             "https://api.deepseek.com/v1",
             "deepseek-chat",
             tr("注册获取Key: https://platform.deepseek.com/api_keys"), False),
            (tr("Google Gemini（免费版）"),
             "https://generativelanguage.googleapis.com/v1beta/openai",
             "gemini-2.0-flash",
             tr("免费获取Key: https://aistudio.google.com/app/apikey"), False),
            (tr("OpenRouter（含永久免费模型）"),
             "https://openrouter.ai/api/v1",
             "meta-llama/llama-3.3-70b-instruct:free",
             tr("注册获取Key: https://openrouter.ai/keys"), False),
            (tr("本地 LM Studio（无需Key）"),
             "http://localhost:1234/v1",
             "local-model",
             tr("启动 LM Studio → Local Server 后使用"), False),
            (tr("本地 Ollama（无需Key）"),
             "http://localhost:11434/v1",
             "qwen2.5:7b",
             tr("安装 Ollama 并运行模型后使用"), False),
            (tr("VIO Agent（服务器端 MCP）"),
             "https://vio.automotive-wan.com:446",
             "Default",
             tr("使用 VIO API Token（不是账号密码）；获取 Agent 列表并选择已配置 MCP 的 Agent。"), True),
            (tr("── 自定义（手动填写下方） ──"), "", "", "", False),
        ]

        preset_row = QHBoxLayout()
        preset_row.addWidget(QLabel(tr("快速选择:")))
        self.ai_preset_combo = _CB2()
        for name, url, model, tip, vio_agent_mode in _AI_PRESETS:
            self.ai_preset_combo.addItem(name, (url, model, tip, vio_agent_mode))
        self.ai_preset_combo.setToolTip(tr("选择预设后自动填充地址和模型名，然后只需粘贴对应的 API Key"))
        preset_row.addWidget(self.ai_preset_combo, 1)
        ai_layout.addLayout(preset_row)

        # 获取Key提示标签
        self.ai_key_tip_label = QLabel("")
        _theme.bind_style(
            self.ai_key_tip_label,
            "QLabel { color: @link-fg; background: @editor-bg; border: 1px solid @chrome-border;"
            " border-left: 3px solid @focus-border; border-radius: 9px; padding: 7px 10px; font-size: 9pt; }"
        )
        self.ai_key_tip_label.setWordWrap(True)
        self.ai_key_tip_label.setVisible(False)
        ai_layout.addWidget(self.ai_key_tip_label)

        def _on_preset_changed(idx):
            url, model, tip, vio_agent_mode = self.ai_preset_combo.itemData(idx)
            if url:
                self.ai_api_url_edit.setText(url)
                self.ai_model_combo.setCurrentText(model)
            if hasattr(self, "ai_vio_agent_mode_cb"):
                self.ai_vio_agent_mode_cb.setChecked(vio_agent_mode)
            if tip:
                self.ai_key_tip_label.setText(f"💡 {tip}")
                self.ai_key_tip_label.setVisible(True)
            else:
                self.ai_key_tip_label.setVisible(False)

        self.ai_preset_combo.currentIndexChanged.connect(_on_preset_changed)

        # API 地址
        api_url_row = QHBoxLayout()
        api_url_row.addWidget(QLabel(tr("API 地址:")))
        self.ai_api_url_edit = QLineEdit()
        self.ai_api_url_edit.setPlaceholderText(tr("例: https://api.groq.com/openai/v1"))
        self.ai_api_url_edit.setText(config.get("ai_chat", {}).get("api_url", ""))
        self.ai_api_url_edit.setToolTip(tr("填写 OpenAI 兼容 API 的基础地址（不含 /chat/completions）"))
        api_url_row.addWidget(self.ai_api_url_edit, 1)
        ai_layout.addLayout(api_url_row)
        # API 密钥
        api_key_row = QHBoxLayout()
        api_key_row.addWidget(QLabel(tr("API 密钥:")))
        self.ai_api_key_edit = QLineEdit()
        self.ai_api_key_edit.setPlaceholderText(tr("粘贴从服务商网站获取的 Key（本地模型可留空）"))
        self.ai_api_key_edit.setEchoMode(QLineEdit.Password)
        self.ai_api_key_edit.setText(config.get("ai_chat", {}).get("api_key", ""))
        # 显示/隐藏密钥按钮
        eye_btn = QPushButton("👁")
        eye_btn.setFixedSize(28, 28)
        eye_btn.setCheckable(True)
        _theme.bind_style(
            eye_btn,
            "QPushButton { border: 1px solid @chrome-border; background: @editor-bg; border-radius: 6px; padding: 0; }"
            "QPushButton:hover { background: @toolbar-hover-bg; }"
            "QPushButton:checked { background: @toolbar-checked-bg; border-color: @toolbar-checked-border; }"
        )
        def _toggle_key_visibility(checked):
            self.ai_api_key_edit.setEchoMode(
                QLineEdit.Normal if checked else QLineEdit.Password
            )
        eye_btn.toggled.connect(_toggle_key_visibility)
        api_key_row.addWidget(self.ai_api_key_edit, 1)
        api_key_row.addWidget(eye_btn)
        ai_layout.addLayout(api_key_row)
        self.ai_insecure_tls_cb = QCheckBox(tr("允许不受信任的 HTTPS 证书（不安全，仅用于内网自签名服务）"))
        self.ai_insecure_tls_cb.setChecked(bool(config.get("ai_chat", {}).get("allow_insecure_tls", False)))
        self.ai_insecure_tls_cb.setToolTip(tr(
            "默认校验证书，并信任 Windows 证书库中的企业根证书。\n"
            "勾选后不校验证书，API 密钥和发送的文件内容可能被中间人截获。"
        ))
        ai_layout.addWidget(self.ai_insecure_tls_cb)
        # 模型名称
        model_row = QHBoxLayout()
        model_row.addWidget(QLabel(tr("模型名称:")))
        self.ai_model_combo = _CB2()
        self.ai_model_combo.setEditable(True)
        self.ai_model_combo.setInsertPolicy(_CB2.NoInsert)
        self.ai_model_combo.setPlaceholderText(tr("先获取模型列表，或手动输入模型/Agent 名称"))
        self.ai_model_combo.setCurrentText(config.get("ai_chat", {}).get("model", ""))
        self.ai_model_combo.setToolTip(tr("从 API 获取可用模型后选择；也可以手动输入模型或 Agent 名称"))
        model_row.addWidget(self.ai_model_combo, 1)
        self.ai_fetch_models_btn = QPushButton(tr("获取模型"))
        self.ai_fetch_models_btn.setToolTip(tr("使用上方 API 地址和密钥读取可用模型/Agent 列表"))
        model_row.addWidget(self.ai_fetch_models_btn)
        ai_layout.addLayout(model_row)
        self.ai_model_status = QLabel("")
        self.ai_model_status.setWordWrap(True)
        _theme.bind_style(self.ai_model_status, "color: @fg-muted; font-size: 8.5pt; padding: 0 4px;")
        ai_layout.addWidget(self.ai_model_status)

        self.ai_vio_agent_mode_cb = QCheckBox(
            tr("VIO Agent 模式（系统提示词和 MCP 工具由 VIO Agent 端配置）")
        )
        self.ai_vio_agent_mode_cb.setChecked(
            bool(config.get("ai_chat", {}).get("vio_agent_mode", False))
        )
        self.ai_vio_agent_mode_cb.setToolTip(tr(
            "此模式只向 VIO 发送 user/assistant 消息；VIO Agent 负责系统提示词和 MCP 工具。"
            "请在 VIO 中配置并授权 TabEx MCP。TabEx 不执行此模式下回复中的本地操作指令。"
            "API 密钥填写 VIO API Token，不是账号密码。"
        ))
        ai_layout.addWidget(self.ai_vio_agent_mode_cb)

        def _fetch_ai_models():
            api_url = self.ai_api_url_edit.text().strip().rstrip("/")
            if not api_url:
                self.ai_model_status.setText(tr("请先填写 API 地址。"))
                return
            if self._models_worker is not None:
                return
            self.ai_fetch_models_btn.setEnabled(False)
            self.ai_fetch_models_btn.setText(tr("获取中…"))
            self.ai_model_status.setText("")
            worker = ModelListWorker(
                api_url, self.ai_api_key_edit.text().strip(), self.ai_insecure_tls_cb.isChecked(), self
            )
            worker.completed.connect(self._on_models_fetched)
            self._models_worker = worker
            worker.start()

        self._models_worker = None
        self.ai_fetch_models_btn.clicked.connect(_fetch_ai_models)
        # 系统提示词
        from PyQt5.QtWidgets import QPlainTextEdit as _PE
        sp_label = QLabel(tr("系统提示词（留空使用默认）:"))
        ai_layout.addWidget(sp_label)
        self.ai_system_prompt_edit = _PE()
        self.ai_system_prompt_edit.setFixedHeight(56)
        self.ai_system_prompt_edit.setPlaceholderText(tr("留空则使用内置提示词（支持文件、目录、脚本与 Git 指令）"))
        self.ai_system_prompt_edit.setPlainText(config.get("ai_chat", {}).get("system_prompt", ""))
        ai_layout.addWidget(self.ai_system_prompt_edit)

        def _update_system_prompt_enabled(vio_agent_mode):
            sp_label.setEnabled(not vio_agent_mode)
            self.ai_system_prompt_edit.setEnabled(not vio_agent_mode)

        self.ai_vio_agent_mode_cb.toggled.connect(_update_system_prompt_enabled)
        _update_system_prompt_enabled(self.ai_vio_agent_mode_cb.isChecked())
        # 面板宽度
        panel_w_row = QHBoxLayout()
        panel_w_row.addWidget(QLabel(tr("面板宽度 (px):")))
        from PyQt5.QtWidgets import QSpinBox as _SB
        self.ai_panel_width_spin = _SB()
        self.ai_panel_width_spin.setRange(200, 800)
        self.ai_panel_width_spin.setValue(config.get("ai_chat", {}).get("panel_width", 360))
        panel_w_row.addWidget(self.ai_panel_width_spin)
        panel_w_row.addStretch(1)
        ai_layout.addLayout(panel_w_row)
        ai_group.setLayout(ai_layout)
        compact_groupbox(ai_group)
        ai_page_layout.addWidget(ai_group)

        mcp_group = QGroupBox(tr("MCP 服务"))
        mcp_layout = QVBoxLayout()
        mcp_config = config.get("mcp", {})
        self.mcp_enabled_cb = QCheckBox(tr("启用 MCP 服务（允许外部 AI 应用调用 TabEx 工具）"))
        self.mcp_enabled_cb.setChecked(bool(mcp_config.get("enabled", False)))
        mcp_layout.addWidget(self.mcp_enabled_cb)

        from PyQt5.QtWidgets import QSpinBox as _McpSpinBox
        mcp_host_row = QHBoxLayout()
        mcp_host_row.addWidget(QLabel(tr("监听地址:")))
        self.mcp_host_edit = QLineEdit()
        self.mcp_host_edit.setText(str(mcp_config.get("host", "127.0.0.1")))
        mcp_host_row.addWidget(self.mcp_host_edit, 1)
        mcp_host_row.addWidget(QLabel(tr("端口:")))
        self.mcp_port_spin = _McpSpinBox()
        self.mcp_port_spin.setRange(1024, 65535)
        self.mcp_port_spin.setValue(int(mcp_config.get("port", 8765)))
        mcp_host_row.addWidget(self.mcp_port_spin)
        mcp_layout.addLayout(mcp_host_row)

        mcp_token_row = QHBoxLayout()
        mcp_token_row.addWidget(QLabel(tr("Bearer Token:")))
        self.mcp_token_edit = QLineEdit()
        token = str(mcp_config.get("token", "") or "")
        if not token:
            import secrets
            token = secrets.token_urlsafe(32)
        self.mcp_token_edit.setText(token)
        self.mcp_token_edit.setEchoMode(QLineEdit.Password)
        mcp_token_row.addWidget(self.mcp_token_edit, 1)
        self.mcp_token_visible_cb = QCheckBox(tr("显示"))
        self.mcp_token_visible_cb.toggled.connect(
            lambda visible: self.mcp_token_edit.setEchoMode(
                QLineEdit.Normal if visible else QLineEdit.Password
            )
        )
        mcp_token_row.addWidget(self.mcp_token_visible_cb)
        self.mcp_token_generate_btn = QPushButton(tr("重新生成"))
        self.mcp_token_generate_btn.clicked.connect(self._generate_mcp_token)
        mcp_token_row.addWidget(self.mcp_token_generate_btn)
        mcp_layout.addLayout(mcp_token_row)

        self.mcp_endpoint_label = QLabel()
        self.mcp_endpoint_label.setWordWrap(True)
        mcp_layout.addWidget(self.mcp_endpoint_label)
        mcp_security_label = QLabel(tr(
            "默认仅监听本机。若 VIO 在另一台机器上，监听地址需设为 0.0.0.0，并在 VIO 中使用此电脑可达的地址。"
            "HTTP 不加密；非本机访问请仅在可信网络使用，并通过 HTTPS 反向代理保护连接。"
        ))
        mcp_security_label.setWordWrap(True)
        _theme.bind_style(
            mcp_security_label,
            "QLabel { color: @fg-muted; background: @editor-bg; border: 1px solid @chrome-border;"
            " border-left: 3px solid #D97706; border-radius: 9px; padding: 7px 10px; font-size: 9pt; }"
        )
        mcp_layout.addWidget(mcp_security_label)

        def _update_mcp_endpoint(*_args):
            self.mcp_endpoint_label.setText(tr("MCP 地址: http://{}:{}/mcp").format(
                self.mcp_host_edit.text().strip() or "127.0.0.1",
                self.mcp_port_spin.value(),
            ))

        self.mcp_host_edit.textChanged.connect(_update_mcp_endpoint)
        self.mcp_port_spin.valueChanged.connect(_update_mcp_endpoint)
        _update_mcp_endpoint()
        mcp_group.setLayout(mcp_layout)
        compact_groupbox(mcp_group)
        mcp_page_layout.addWidget(mcp_group)

        ai_page_layout.addStretch(1)
        mcp_page_layout.addStretch(1)
        self.settings_tabs.addTab(self.ai_page, tr("AI 助手"))
        self.settings_tabs.addTab(self.mcp_page, tr("MCP"))

    def _add_update_group(self, config, general_layout, compact_groupbox):
        from PyQt5.QtWidgets import QGroupBox, QHBoxLayout
        update_group = QGroupBox(tr("版本与更新"))
        update_group_layout = QVBoxLayout()
        update_link = QLabel()
        update_link.setText('{}: {} <a href="{}">{}</a>'.format(
            tr("检查更新"), tr("当前版本：v{}").format(APP_VERSION), UPDATE_RELEASES_PAGE, tr("打开发布页")))
        update_link.setOpenExternalLinks(True)
        _theme.bind_style(update_link, "QLabel { padding: 2px 0; color: @fg; }")
        update_link.setTextFormat(Qt.RichText)
        update_link.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        update_link.setToolTip(tr("点击链接在浏览器中打开 GitHub Releases 页面"))
        update_link.setWordWrap(False)
        update_row = QHBoxLayout()
        update_row.setContentsMargins(0, 0, 0, 0)
        update_row.setSpacing(10)
        update_row.addWidget(update_link)
        self.check_update_button = QPushButton(tr("立即检查"), self)
        self.check_update_button.setToolTip(tr("查询 GitHub 上的最新发布版本，只提示不下载"))
        self.check_update_button.clicked.connect(self._check_updates_now)
        update_row.addWidget(self.check_update_button)
        update_row.addStretch(1)
        update_group_layout.addLayout(update_row)
        self.auto_update_cb = QCheckBox(tr("自动检查新版本（每天最多一次，只提示不下载）"), self)
        self.auto_update_cb.setChecked(bool(config.get("auto_update_check", False)))
        update_group_layout.addWidget(self.auto_update_cb)
        update_group.setLayout(update_group_layout)
        compact_groupbox(update_group)
        general_layout.addWidget(update_group)

    def _finish_layout(self, main_layout):
        from PyQt5.QtWidgets import QDialogButtonBox, QHBoxLayout, QLineEdit, QListWidget, QToolButton
        main_vertical_layout = QVBoxLayout()
        main_vertical_layout.addWidget(self.settings_tabs, 1)
        bottom_layout = QVBoxLayout()
        bottom_layout.setSpacing(8)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel, parent=self)
        ok_btn = buttons.button(QDialogButtonBox.Ok)
        cancel_btn = buttons.button(QDialogButtonBox.Cancel)
        if ok_btn is not None:
            ok_btn.setText(tr("确定"))
            ok_btn.setDefault(True)
            ok_btn.setMinimumWidth(84)
        if cancel_btn is not None:
            cancel_btn.setText(tr("取消"))
            cancel_btn.setMinimumWidth(84)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        bottom_layout.setContentsMargins(0, 4, 0, 0)
        bottom_layout.addWidget(buttons)
        
        main_vertical_layout.addLayout(bottom_layout)
        
        # 主布局拼接
        self.settings_navigation = QListWidget(self)
        self.settings_navigation.setObjectName('tabexSideNav')
        self.settings_navigation.setAccessibleName(tr('设置'))
        # 首次布局前应用样式，避免 Qt 按不含内边距的行高缓存各项位置。
        self.settings_navigation.ensurePolished()
        labels = [self.settings_tabs.tabText(index) for index in range(self.settings_tabs.count())]
        self.settings_navigation.addItems(labels)
        self.settings_navigation.setFixedWidth(max(118, max(self.fontMetrics().horizontalAdvance(label)
                                                            for label in labels) + 48))
        self.settings_tabs.tabBar().hide()
        self.settings_navigation.currentRowChanged.connect(self.settings_tabs.setCurrentIndex)
        self.settings_tabs.currentChanged.connect(self.settings_navigation.setCurrentRow)
        self.settings_navigation.setCurrentRow(0)
        sidebar = QVBoxLayout()
        sidebar.setSpacing(6)
        self.settings_search = QLineEdit(self)
        self.settings_search.setPlaceholderText(tr('搜索设置'))
        self.settings_search.setClearButtonEnabled(True)
        self.settings_search.setFixedWidth(self.settings_navigation.width())
        self.settings_search.installEventFilter(self)
        self.settings_search.textChanged.connect(self._search_settings)
        sidebar.addWidget(self.settings_search)
        self.match_controls = QHBoxLayout()
        self.match_count = QLabel(self)
        self.match_controls.addWidget(self.match_count, 1)
        for step, text in ((-1, '↑'), (1, '↓')):
            button = QToolButton(self)
            button.setText(text)
            button.setAccessibleName(tr("上一项") if step < 0 else tr("下一项"))
            button.clicked.connect(lambda checked=False, delta=step: self._step_setting(delta))
            self.match_controls.addWidget(button)
        sidebar.addLayout(self.match_controls)
        sidebar.addWidget(self.settings_navigation, 1)
        main_layout.addLayout(sidebar)
        main_layout.addLayout(main_vertical_layout, 1)
        self._setting_highlight = None
        self._reveal_timer = QTimer(self)
        self._reveal_timer.setSingleShot(True)
        self._reveal_timer.timeout.connect(self._reveal_setting)
        self._search_settings('')

        self._auto_height_timer = QTimer(self)
        self._auto_height_timer.setSingleShot(True)
        self._auto_height_timer.timeout.connect(self._apply_auto_height)
        self._auto_height_timer.start(0)

    def eventFilter(self, watched, event):
        if (watched is getattr(self, 'settings_search', None) and event.type() == QEvent.KeyPress
                and watched.text()):
            if event.key() == Qt.Key_Escape:
                watched.clear()
                return True
            if event.key() in (Qt.Key_Up, Qt.Key_Down, Qt.Key_Enter, Qt.Key_Return):
                self._step_setting(-1 if event.key() == Qt.Key_Up else 1)
                return True
        return super().eventFilter(watched, event)

    def _search_settings(self, text):
        from PyQt5.QtWidgets import QGroupBox, QKeySequenceEdit
        words = text.casefold().split()
        self._setting_matches = []
        self._setting_index = 0
        for i in range(self.match_controls.count()):
            self.match_controls.itemAt(i).widget().setVisible(bool(words))
        if words:
            for page_index in range(self.settings_tabs.count()):
                page = self.settings_tabs.widget(page_index)
                for widget in page.findChildren((QGroupBox, QCheckBox, QPushButton, QLabel, QKeySequenceEdit)):
                    if not widget.isVisibleTo(page):
                        continue
                    if isinstance(widget, QGroupBox):
                        value = widget.title()
                    elif isinstance(widget, QKeySequenceEdit):
                        value = widget.keySequence().toString()
                    else:
                        value = widget.text()
                    if value and all(word in value.casefold() for word in words):
                        self._setting_matches.append((page_index, widget))
        self._step_setting(0)

    def _step_setting(self, delta):
        from PyQt5.QtWidgets import QFrame
        self._reveal_timer.stop()
        if self._setting_highlight is not None:
            self._setting_highlight.hide()
            self._setting_highlight.deleteLater()
            self._setting_highlight = None
        total = len(self._setting_matches)
        if not total:
            self.match_count.setText(tr("无匹配"))
            return
        self._setting_index = (self._setting_index + delta) % total
        self.match_count.setText(f'{self._setting_index + 1} / {total}')
        page_index, target = self._setting_matches[self._setting_index]
        self.settings_tabs.setCurrentIndex(page_index)
        highlight = self._setting_highlight = QFrame(target)
        highlight.setAttribute(Qt.WA_TransparentForMouseEvents)
        _theme.bind_style(highlight, 'QFrame { border: 2px solid @focus-border; border-radius: 5px; }')
        self._reveal_timer.start(0)

    def _reveal_setting(self):
        from PyQt5.QtWidgets import QScrollArea
        target = self._setting_highlight.parentWidget()
        parent = target.parentWidget()
        while parent is not None and parent is not self:
            if isinstance(parent, QScrollArea):
                parent.ensureWidgetVisible(target)
            parent = parent.parentWidget()
        self._setting_highlight.setGeometry(target.rect())
        self._setting_highlight.show()

    def _apply_auto_height(self):
        from PyQt5.QtWidgets import QApplication
        screen = self.screen() or QApplication.primaryScreen()
        screen_geo = screen.availableGeometry()
        self.resize(min(self.width(), screen_geo.width()), min(self.height(), int(screen_geo.height() * 0.9)))
    
    def _is_auto_startup_enabled(self):
        """检查是否已启用开机启动"""
        from .system import get_startup_shortcut_path
        try:
            return os.path.exists(get_startup_shortcut_path())
        except Exception:
            return False

    def _startup_target_mismatch(self):
        """开机启动快捷方式存在但不指向当前程序时，返回它的目标路径。"""
        from .system import get_startup_shortcut_path, read_shortcut_target, same_file_path
        exe_path = self._get_exe_path()
        if not exe_path or not self._is_auto_startup_enabled():
            return ''
        target = read_shortcut_target(get_startup_shortcut_path())
        return '' if same_file_path(target, exe_path) else (target or '?')

    def _set_auto_startup(self, enabled):
        """设置开机启动"""
        from .system import get_startup_shortcut_path, get_startup_shortcut_paths, write_startup_shortcut
        try:
            shortcut_path = get_startup_shortcut_path()

            if enabled:
                exe_path = self._get_exe_path()
                if not exe_path or not os.path.exists(exe_path):
                    show_toast(self.parent(), tr("错误"), tr("未找到 TabEx.exe，请确保程序已正确安装"), level="error")
                    return False
                write_startup_shortcut(exe_path, shortcut_path)
                show_toast(self.parent(), tr("成功"), tr("已启用开机自动启动"), level="success")
                return True
            else:
                removed = False
                for path in get_startup_shortcut_paths():
                    if os.path.exists(path):
                        os.remove(path)
                        removed = True
                if removed:
                    show_toast(self.parent(), tr("成功"), tr("已禁用开机自动启动"), level="success")
                return True
        except Exception as e:
            show_toast(self.parent(), tr("错误"), tr("设置开机启动失败: {}").format(e), level="error")
            return False
    
    def _get_exe_path(self):
        """获取 TabEx.exe 路径"""
        # 如果是打包的exe，使用sys.executable
        import sys
        if getattr(sys, 'frozen', False):
            return sys.executable
        
        # 源码运行时优先使用新名称，也兼容旧版 EXE。
        script_dir = get_app_base_dir()
        for name in ("TabEx.exe", "TabExplorer.exe"):
            for directory in (script_dir, os.path.dirname(script_dir)):
                exe_path = os.path.join(directory, name)
                if os.path.exists(exe_path):
                    return exe_path
        
        return None

    def _on_models_fetched(self, names, error):
        worker, self._models_worker = self._models_worker, None
        if worker is not None:
            worker.wait(2000)
            worker.deleteLater()
        self.ai_fetch_models_btn.setEnabled(True)
        self.ai_fetch_models_btn.setText(tr("获取模型"))
        if error:
            self.ai_model_status.setText(tr("获取模型失败: {}").format(error))
            return
        if not names:
            self.ai_model_status.setText(tr("接口未返回可用模型/Agent。请在服务端创建或授权 Agent 后重试。"))
            return
        current_model = self.ai_model_combo.currentText().strip()
        self.ai_model_combo.clear()
        self.ai_model_combo.addItems(names)
        if current_model in names:
            self.ai_model_combo.setCurrentText(current_model)
        else:
            self.ai_model_combo.setCurrentIndex(-1)
            self.ai_model_combo.setEditText("")
        self.ai_model_status.setText(tr("已获取 {} 个可用模型/Agent。请选择一个。").format(len(names)))

    def done(self, result):
        from .system import _retain_thread_until_finished
        models_worker, self._models_worker = getattr(self, '_models_worker', None), None
        if models_worker is not None:
            try:
                models_worker.completed.disconnect(self._on_models_fetched)
            except (TypeError, RuntimeError):
                pass
            models_worker.requestInterruption()
            _retain_thread_until_finished(models_worker)
        super().done(result)

    def _create_hotkey_group(self, config, compact_widget):
        """每个命令一行：启用开关 + 按键录制框 + 清空按钮；共用开关的命令联动勾选。"""
        from PyQt5.QtWidgets import QGroupBox, QGridLayout, QHBoxLayout, QKeySequenceEdit, QToolButton, QScrollArea, QWidget
        from PyQt5.QtGui import QKeySequence
        group = QGroupBox(tr("快捷键设置"))
        group_layout = QVBoxLayout(group)
        rows_widget = QWidget()
        rows_layout = QVBoxLayout(rows_widget)
        rows_layout.setContentsMargins(0, 0, 4, 0)
        grid = QGridLayout()
        rows_layout.addLayout(grid)
        grid.setContentsMargins(0, 0, 4, 0)
        grid.setColumnStretch(1, 1)
        hotkeys = config.get("hotkeys", {})
        bindings = _hotkey_bindings(config)
        self.hotkey_edits = {}
        switches = {}

        def keep_first_chord(edit, sequence):
            if sequence.count() > 1:
                edit.setKeySequence(QKeySequence(sequence[0]))

        for row, (command, enable_key, _default, label) in enumerate(HOTKEY_COMMANDS):
            switch = QCheckBox(tr(label))
            if enable_key is None:
                switch.setChecked(True)
                switch.setEnabled(False)
                switch.setToolTip(tr("始终启用，清空按键即可停用"))
            elif enable_key in switches:
                partner = switches[enable_key]
                switch.setChecked(partner.isChecked())
                switch.toggled.connect(partner.setChecked)
                partner.toggled.connect(switch.setChecked)
            else:
                switch.setChecked(hotkeys.get(enable_key, True))
                switches[enable_key] = switch
                setattr(self, 'hotkey_' + enable_key, switch)
            edit = QKeySequenceEdit(QKeySequence(bindings[command], QKeySequence.PortableText), rows_widget)
            edit.setAccessibleName(tr(label))
            edit.keySequenceChanged.connect(lambda sequence, target=edit: keep_first_chord(target, sequence))
            clear = QToolButton(rows_widget)
            clear.setText('×')
            clear.setToolTip(tr("清空按键"))
            clear.setAccessibleName(tr("清空按键"))
            clear.clicked.connect(edit.clear)
            for widget in (switch, edit):
                compact_widget(widget)
            grid.addWidget(switch, row, 0)
            grid.addWidget(edit, row, 1)
            grid.addWidget(clear, row, 2)
            self.hotkey_edits[command] = edit
        self.hotkey_switch_tab_number = QCheckBox(tr("切换到第 N 个标签（Ctrl+9 为最后一个）"))
        self.hotkey_switch_tab_number.setChecked(hotkeys.get("switch_tab_number", True))
        number_keys = QLabel("Ctrl+1…9")
        for widget in (self.hotkey_switch_tab_number, number_keys):
            compact_widget(widget)
        number_row = QHBoxLayout()
        number_row.addWidget(self.hotkey_switch_tab_number)
        number_row.addStretch(1)
        number_row.addWidget(number_keys)
        rows_layout.addLayout(number_row)
        # 行数较多，放进滚动区，避免设置窗口在 1080p 屏幕上超高
        scroll = QScrollArea(group)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QScrollArea.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        scroll.setWidget(rows_widget)
        row_height = max(edit.sizeHint().height(), switch.sizeHint().height()) + max(grid.verticalSpacing(), 0)
        scroll.setFixedHeight(row_height * 9)
        group_layout.addWidget(scroll)
        tip_label = QLabel(tr("💡 点击按键框后直接按下新组合；需包含 Ctrl 或 Alt（F1–F24 可单独使用）。取消勾选或清空按键可停用。"))
        tip_label.setWordWrap(True)
        _theme.bind_style(
            tip_label,
            "QLabel { color: @fg-muted; background: @editor-bg; border: 1px solid @chrome-border;"
            " padding: 8px 10px; border-radius: 9px; font-size: 9pt; }"
        )
        rows_layout.addWidget(tip_label)
        reset_button = QPushButton(tr("恢复默认按键"), rows_widget)
        reset_button.clicked.connect(self._reset_hotkey_bindings)
        rows_layout.addWidget(reset_button, 0, Qt.AlignRight)
        self._hotkey_group = group
        return group

    def _reset_hotkey_bindings(self):
        from PyQt5.QtGui import QKeySequence
        for command, _enable_key, default, _label in HOTKEY_COMMANDS:
            self.hotkey_edits[command].setKeySequence(QKeySequence(default, QKeySequence.PortableText))

    def _generate_mcp_token(self):
        import secrets
        self.mcp_token_edit.setText(secrets.token_urlsafe(32))

    def _collect_hotkey_bindings(self):
        """读取按键框，返回 (规范化后的绑定, 错误说明列表)。"""
        from PyQt5.QtGui import QKeySequence
        bindings = {}
        for command, edit in self.hotkey_edits.items():
            text = edit.keySequence().toString(QKeySequence.PortableText).split(', ')[0]
            parsed = _parse_hotkey(text)
            bindings[command] = _format_hotkey(*parsed) if parsed else text
        return bindings, _validate_hotkey_bindings(bindings, self.hotkey_switch_tab_number.isChecked())

    def _check_updates_now(self):
        owner = self.parent()
        if owner is not None and hasattr(owner, 'check_for_updates'):
            owner.check_for_updates(manual=True)

    def edit_external_tools(self):
        from .context_tools import ContextToolsDialog
        if self.external_tools is None:
            from PyQt5.QtWidgets import QMessageBox
            QMessageBox.warning(self, tr("外部工具"), self._external_tools_error)
            return
        owner = self.parent()
        context = owner._external_tool_context() if hasattr(owner, '_external_tool_context') else None
        dialog = ContextToolsDialog(self.external_tools, self, context)
        if dialog.exec_():
            self.external_tools = dialog.tools
        dialog.deleteLater()

    def _manage_optional_component(self, component_id):
        from PyQt5.QtWidgets import QMessageBox
        from .optional_components import COMPONENTS, component_installed, remove_component

        component = COMPONENTS[component_id]
        button = self._component_buttons[component_id]
        status = self._component_status_labels[component_id]
        if self._component_workers:
            QMessageBox.information(self, tr("组件操作中"), tr("请等待当前组件操作完成。"))
            return
        if component_installed(component_id):
            frozen = getattr(sys, 'frozen', False)
            message = tr("确定卸载 {} 吗？").format(tr(component['name']))
            if not frozen:
                message += '\n\n' + tr(
                    "将从当前 Python 环境卸载该组件的主要包，可能影响构建和测试。"
                    "其他可能共用的依赖会保留。\nPython：{}"
                ).format(sys.executable)
            answer = QMessageBox.question(
                self, tr("卸载可选组件"), message,
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No,
            )
            if answer != QMessageBox.Yes:
                return
            if not frozen:
                self._start_optional_component_operation(component_id, uninstall=True)
                return
            try:
                remove_component(component_id)
            except OSError as error:
                QMessageBox.warning(self, tr("卸载失败"), str(error))
                return
            checkbox = self.optional_component_checkboxes[component_id]
            checkbox.blockSignals(True)
            checkbox.setChecked(False)
            checkbox.blockSignals(False)
            checkbox.setEnabled(False)
            status.setText(tr("重启后卸载"))
            button.setEnabled(False)
            QMessageBox.information(self, tr("可选组件"), tr("将在 TabEx 下次启动时卸载该组件。"))
            return

        self._start_optional_component_install(component_id)

    def _optional_component_toggled(self, component_id, enabled):
        from .optional_components import component_installed
        if enabled and not component_installed(component_id):
            self._start_optional_component_install(component_id)

    def _start_optional_component_install(self, component_id):
        self._start_optional_component_operation(component_id, uninstall=False)

    def _start_optional_component_operation(self, component_id, uninstall):
        if self._component_workers:
            from PyQt5.QtWidgets import QMessageBox
            QMessageBox.information(self, tr("组件操作中"), tr("请等待当前组件操作完成。"))
            if not uninstall:
                checkbox = self.optional_component_checkboxes[component_id]
                checkbox.blockSignals(True)
                checkbox.setChecked(False)
                checkbox.blockSignals(False)
            return
        status = self._component_status_labels[component_id]
        button = self._component_buttons[component_id]
        button.setEnabled(False)
        self.optional_component_checkboxes[component_id].setEnabled(False)
        status.setText(tr("正在准备卸载…") if uninstall else tr("正在准备安装…"))
        worker = OptionalComponentWorker(component_id, self, uninstall=uninstall)
        self._component_workers[component_id] = worker
        worker.progress.connect(
            lambda key, message: self._component_status_labels[key].setText(message)
        )
        worker.completed.connect(self._optional_component_removed if uninstall
                                 else self._optional_component_completed)
        worker.finished.connect(lambda key=component_id: self._component_workers.pop(key, None))
        worker.start()

    def _optional_component_completed(self, component_id, success, error):
        from PyQt5.QtWidgets import QMessageBox
        from .optional_components import COMPONENTS, component_installed

        component = COMPONENTS[component_id]
        installed = success and component_installed(component_id)
        status = self._component_status_labels[component_id]
        button = self._component_buttons[component_id]
        status.setText(tr("已安装") if installed else tr("未安装"))
        button.setText(tr("卸载") if installed else tr("下载并安装"))
        button.setEnabled(True)
        self.optional_component_checkboxes[component_id].setEnabled(True)
        if installed:
            checkbox = self.optional_component_checkboxes[component_id]
            checkbox.blockSignals(True)
            checkbox.setChecked(True)
            checkbox.blockSignals(False)
            QMessageBox.information(
                self, tr("可选组件"),
                tr("{} 已安装。请重启 TabEx 后使用。").format(tr(component['name'])),
            )
        else:
            checkbox = self.optional_component_checkboxes[component_id]
            checkbox.blockSignals(True)
            checkbox.setChecked(False)
            checkbox.blockSignals(False)
            QMessageBox.warning(self, tr("安装失败"), error or tr("组件安装后未检测到所需模块。"))

    def _optional_component_removed(self, component_id, success, error):
        from PyQt5.QtWidgets import QMessageBox
        from .optional_components import COMPONENTS, component_installed

        installed = component_installed(component_id)
        checkbox = self.optional_component_checkboxes[component_id]
        checkbox.setEnabled(True)
        if not installed:
            checkbox.blockSignals(True)
            checkbox.setChecked(False)
            checkbox.blockSignals(False)
        self._component_status_labels[component_id].setText(tr("已安装") if installed else tr("未安装"))
        button = self._component_buttons[component_id]
        button.setText(tr("卸载") if installed else tr("下载并安装"))
        button.setEnabled(True)
        if success and not installed:
            QMessageBox.information(
                self, tr("可选组件"),
                tr("{} 已卸载。请重启 TabEx 后重新安装或使用。").format(tr(COMPONENTS[component_id]['name'])),
            )
        else:
            QMessageBox.warning(self, tr("卸载失败"), error or tr("卸载后仍检测到组件，请检查其他 Python 包路径。"))

    def reject(self):
        if any(worker.isRunning() for worker in self._component_workers.values()):
            from PyQt5.QtWidgets import QMessageBox
            QMessageBox.information(self, tr("组件操作中"), tr("请等待组件操作完成后再关闭设置窗口。"))
            return
        super().reject()

    def accept(self):
        """保存设置"""
        from PyQt5.QtWidgets import QMessageBox
        if any(worker.isRunning() for worker in self._component_workers.values()):
            QMessageBox.information(self, tr("组件操作中"), tr("请等待组件操作完成后再关闭设置窗口。"))
            return
        hotkey_bindings, hotkey_errors = self._collect_hotkey_bindings()
        if hotkey_errors:
            from PyQt5.QtWidgets import QMessageBox
            self.settings_tabs.setCurrentWidget(self._hotkey_group.parentWidget())
            QMessageBox.warning(self, tr("快捷键冲突"), '\n'.join(hotkey_errors))
            return
        if ENABLE_AI_MCP and self.ai_vio_agent_mode_cb.isChecked():
            vio_model = self.ai_model_combo.currentText().strip()
            if not vio_model or vio_model.upper().startswith("VIO:"):
                self.settings_tabs.setCurrentWidget(self.ai_page)
                QMessageBox.warning(
                    self, tr("VIO Agent 设置无效"),
                    tr("请获取 VIO 模型/Agent 列表并选择一个 Agent；VIO: 前缀的直连模型已停用。"),
                )
                return
        if ENABLE_AI_MCP:
            import ipaddress
            mcp_enabled = self.mcp_enabled_cb.isChecked()
            mcp_host = self.mcp_host_edit.text().strip()
            try:
                parsed_host = ipaddress.ip_address(mcp_host)
                if not isinstance(parsed_host, ipaddress.IPv4Address):
                    raise ValueError("IPv4 address required")
            except ValueError:
                if mcp_enabled:
                    self.settings_tabs.setCurrentWidget(self.mcp_page)
                    QMessageBox.warning(self, tr("MCP 设置无效"), tr("监听地址必须是有效的 IPv4 地址。"))
                    return
                mcp_host = "127.0.0.1"
                parsed_host = ipaddress.ip_address(mcp_host)
            mcp_token = self.mcp_token_edit.text().strip()
            if mcp_enabled and (len(mcp_token) < 24 or not mcp_token.isascii()):
                self.settings_tabs.setCurrentWidget(self.mcp_page)
                QMessageBox.warning(
                    self, tr("MCP 设置无效"),
                    tr("启用 MCP 时，Bearer Token 至少需要 24 个 ASCII 字符。"),
                )
                return
            if mcp_enabled and not parsed_host.is_loopback:
                answer = QMessageBox.warning(
                    self, tr("MCP 网络监听风险"),
                    tr("非本机 MCP 连接使用未加密的 HTTP，Bearer Token 和文件内容可能被同一网络上的其他设备截获。"
                       "建议仅绑定本机，或通过 HTTPS 反向代理保护。仍要启用吗？"),
                    QMessageBox.Yes | QMessageBox.No, QMessageBox.No,
                )
                if answer != QMessageBox.Yes:
                    return
        # 保存所有设置到 parent (MainWindow)
        if self.parent():
            # 处理开机启动设置
            auto_startup_enabled = self.auto_startup_cb.isChecked()
            current_enabled = self._is_auto_startup_enabled()
            if auto_startup_enabled != current_enabled or (auto_startup_enabled and self._startup_target_mismatch()):
                self._set_auto_startup(auto_startup_enabled)
            
            self.parent().config["enable_explorer_monitor"] = self.monitor_cb.isChecked()
            self.parent().config["explorer_monitor_interval"] = self.interval_spinbox.value()
            self.parent().config["tab_hibernate_minutes"] = self.tab_hibernate_spin.value()
            self.parent().config["screenshot_history_retention_days"] = self.screenshot_retention_spin.value()
            self.parent().config["debug_mode"] = self.debug_mode_cb.isChecked()
            self.parent().config["explorer_monitor_debug"] = self.explorer_monitor_debug_cb.isChecked()
            self.parent().config["file_op_max_workers"] = self.file_op_workers_spin.value()
            self.parent().config["file_op_speed_limit"] = int(self.speed_limit_combo.currentData() or 0)
            self.parent().config["show_resource_usage_in_statusbar"] = self.resource_usage_cb.isChecked()
            self.parent().config["enable_worktime"] = self.worktime_cb.isChecked()

            self.parent().config["show_tab_group_markers"] = self.show_tab_group_markers_cb.isChecked()
            self.parent().config["multi_row_tabs"] = self.multi_row_tabs_cb.isChecked()
            self.parent().config["background_warmup"] = self.background_warmup_cb.isChecked()
            self.parent().config["enable_cache_tabs"] = self.cache_tabs_cb.isChecked()
            self.parent().config["enable_tortoisegit_buttons"] = self.tortoisegit_buttons_cb.isChecked()
            self.parent().config["preferred_terminal_tool"] = normalize_terminal_tool_name(self.preferred_terminal_combo.currentData())
            if self.external_tools is not None:
                self.parent().config["external_tools"] = self.external_tools
            self.parent().config['optional_components'] = {
                component_id: checkbox.isChecked()
                for component_id, checkbox in self.optional_component_checkboxes.items()
            }
            # 保存路径栏分隔符设置
            self.parent().config["breadcrumb_copy_separator"] = self.path_separator_combo.currentData()
            
            # 保存快捷键配置
            self.parent().config["hotkeys"] = {
                "new_tab": self.hotkey_new_tab.isChecked(),
                "close_tab": self.hotkey_close_tab.isChecked(),
                "reopen_tab": self.hotkey_reopen_tab.isChecked(),
                "switch_tab": self.hotkey_switch_tab.isChecked(),
                "switch_tab_number": self.hotkey_switch_tab_number.isChecked(),
                "search": self.hotkey_search.isChecked(),
                "quick_find_current_dir": self.hotkey_quick_find_current_dir.isChecked(),
                "navigate": self.hotkey_navigate.isChecked(),
                "go_up": self.hotkey_go_up.isChecked(),
                "refresh": self.hotkey_refresh.isChecked(),
                "add_bookmark": self.hotkey_add_bookmark.isChecked(),
                "quick_copy": self.hotkey_quick_copy.isChecked(),
                "quick_paste": self.hotkey_quick_paste.isChecked(),
                "quick_delete": self.hotkey_quick_delete.isChecked(),
                "cancel_file_op": self.hotkey_cancel_file_op.isChecked(),
                "copy_filename": self.hotkey_copy_filename.isChecked(),
                "copy_filepath": self.hotkey_copy_filepath.isChecked(),
                "screenshot": self.hotkey_screenshot.isChecked()
            }
            self.parent().config["hotkey_bindings"] = hotkey_bindings
            self.parent().config["auto_update_check"] = self.auto_update_cb.isChecked()
            self.parent().config["theme"] = self.theme_combo.currentData()
            
            # 保存到文件
            self.parent().save_config()
            # 刷新所有tab的路径栏分隔符显示（立即生效）
            mainwin = self.parent()
            if hasattr(mainwin, 'tab_widget') and hasattr(mainwin, 'get_tab_widget'):
                for i in range(mainwin.tab_widget.count()):
                    tab = mainwin.get_tab_widget(i)
                    if hasattr(tab, 'path_bar') and hasattr(tab, 'current_path'):
                        # 强制重设路径，确保分隔符立即生效
                        tab.path_bar.set_path(tab.current_path)
            # 应用设置
            set_debug_mode(self.parent().config.get("debug_mode", False))
            set_explorer_monitor_debug(self.parent().config.get("explorer_monitor_debug", False))
            if hasattr(self.parent(), 'apply_resource_usage_config'):
                self.parent().apply_resource_usage_config()
            if hasattr(self.parent(), 'apply_tab_group_markers_config'):
                self.parent().apply_tab_group_markers_config()
            if hasattr(self.parent(), 'apply_worktime_config'):
                self.parent().apply_worktime_config()
            self.parent().apply_tortoisegit_buttons_config()
            # 重新设置快捷键
            self.parent().setup_shortcuts()
            # 保存 AI 助手设置
            if ENABLE_AI_MCP:
                ai_enabled = self.ai_enabled_cb.isChecked()
                self.parent().config["ai_chat"] = {
                    "enabled": ai_enabled,
                    "api_url": self.ai_api_url_edit.text().strip(),
                    "api_key": self.ai_api_key_edit.text().strip(),
                    "model": self.ai_model_combo.currentText().strip() or "gpt-3.5-turbo",
                    "system_prompt": self.ai_system_prompt_edit.toPlainText().strip(),
                    "vio_agent_mode": self.ai_vio_agent_mode_cb.isChecked(),
                    "panel_width": self.ai_panel_width_spin.value(),
                    "allow_insecure_tls": self.ai_insecure_tls_cb.isChecked(),
                }
                self.parent().config["mcp"] = {
                    "enabled": mcp_enabled,
                    "host": mcp_host,
                    "port": self.mcp_port_spin.value(),
                    "token": mcp_token,
                }

            # 保存语言设置并应用
            new_lang = self.lang_combo.currentData()
            old_lang = self.parent().config.get("language", "zh")
            self.parent().config["language"] = new_lang
            _set_app_language(new_lang)

            self.parent().save_config()
            # 立即更新标题栏 AI 按钮显隐
            if ENABLE_AI_MCP and hasattr(self.parent(), 'ai_chat_btn'):
                self.parent().ai_chat_btn.setVisible(ai_enabled)
                if not ai_enabled and getattr(self.parent(), 'chat_panel', None) is not None:
                    self.parent().chat_panel.setVisible(False)

            # 语言切换提示（部分静态 UI 需重启生效）
            if new_lang != old_lang:
                from PyQt5.QtWidgets import QMessageBox
                if new_lang == "en":
                    QMessageBox.information(self, "Language Changed",
                        "Language set to English.\nSome UI elements will update after restart.")
                else:
                    QMessageBox.information(self, "语言已切换",
                        "界面语言已切换为中文。\n部分界面元素重启后生效。")
        
        super().accept()
