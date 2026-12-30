"""截图工具栏：矢量图标、标注选项、精确尺寸/比例面板与输出美化面板。"""

from PyQt5.QtCore import QSize, Qt, pyqtSignal
from PyQt5.QtGui import QColor
from PyQt5.QtWidgets import (
    QCheckBox, QComboBox, QFrame, QHBoxLayout, QLabel, QSpinBox, QToolButton, QVBoxLayout, QWidget,
)

from . import theme as _theme
from .i18n import tr
from .screenshot_annotate import ACCENT, EFFECT_KINDS, PALETTE, WIDTHS
from .screenshot_beautify import OPTION_ORDER, normalize
from .screenshot_icons import make_icon

TOOLS = (
    ('rect', 'rect', '矩形'), ('ellipse', 'ellipse', '椭圆'), ('arrow', 'arrow', '箭头'),
    ('polyarrow', 'polyarrow', '折线箭头'), ('line', 'line', '直线'), ('pen', 'pen', '画笔'),
    ('highlight', 'highlight', '荧光笔'), ('mosaic', 'mosaic', '马赛克'), ('blur', 'blur', '模糊'),
    ('text', 'text', '文字'), ('number', 'number', '序号'), ('eraser', 'eraser', '橡皮'),
)
ACTIONS = (
    ('undo', 'undo', '撤销 (Ctrl+Z)'), ('redo', 'redo', '重做 (Ctrl+Y)'),
    ('geometry', 'geometry', '精确尺寸与比例'), ('beautify', 'beautify', '输出美化（留白/圆角/阴影）'),
    ('pin', 'pin', '贴图 (F3)'), ('save', 'save', '保存 (Ctrl+S)'),
    ('save_default', 'save_default', '默认保存并复制文件路径'),
    ('scroll', 'scroll', '长截图'), ('ocr', 'ocr', '离线文字识别 (Ctrl+T)'),
    ('history', 'history', '截图历史图库'), ('cancel', 'cancel', '取消 (Esc)'),
    ('copy', 'copy', '复制到剪贴板 (Enter)'),
)
PIN_ACTIONS = (
    ('undo', 'undo', '撤销 (Ctrl+Z)'), ('redo', 'redo', '重做 (Ctrl+Y)'), ('save', 'save', '保存 (Ctrl+S)'),
    ('copy', 'copy', '复制到剪贴板 (Enter)'), ('done', 'cancel', '完成标注 (Esc)'),
)
INLINE_ACTIONS = ('undo', 'redo')
CHECKABLE_ACTIONS = ('geometry', 'beautify')
RATIOS = (('自由', 0.0), ('1:1', 1.0), ('4:3', 4 / 3), ('3:2', 3 / 2), ('16:9', 16 / 9), ('9:16', 9 / 16))
BUTTON = 32
ICON = 20
TOOLBAR_STYLE = (
    "#screenshotToolbar { background: @surface-card; border: 1px solid @chrome-border; border-radius: 12px; }"
    "#screenshotToolbar QToolButton { border: 1px solid transparent; border-radius: 8px; background: transparent; }"
    "#screenshotToolbar QToolButton:hover { background: @toolbar-hover-bg; }"
    "#screenshotToolbar QToolButton:checked { background: @toolbar-checked-bg; border-color: @focus-border; }"
    "#screenshotToolbar QToolButton:disabled { background: transparent; }"
    "#screenshotToolbar QLabel { color: @fg; font-size: 12px; }"
    "#screenshotToolbar QCheckBox { color: @fg; font-size: 12px; spacing: 5px; }"
    "#screenshotToolbar QSpinBox, #screenshotToolbar QComboBox { background: @input-bg; color: @input-fg; "
    "border: 1px solid @input-border; border-radius: 7px; padding: 2px 4px; min-height: 20px; }"
    "#screenshotToolbar QSpinBox:focus, #screenshotToolbar QComboBox:focus { border-color: @focus-border; }"
    "#screenshotToolbar QFrame#toolbarSeparator { background: @chrome-border; max-width: 1px; min-width: 1px; }"
)


def _refresh_capture_icon(widget):
    if isinstance(widget, QToolButton) and (name := widget.property('captureIcon')):
        widget.setIcon(make_icon(name, _theme.color('fg'), disabled_color=_theme.color('fg-disabled')))


_theme.add_widget_hook(_refresh_capture_icon)


class _GeometrySpin(QSpinBox):
    def keyPressEvent(self, event):
        if event.key() in (Qt.Key_Return, Qt.Key_Enter, Qt.Key_Escape):
            self.interpretText()
            parent = self.window()
            if parent is not None:
                parent.setFocus()
            event.accept()
            return
        super().keyPressEvent(event)


class _Toolbar(QFrame):
    toolChanged = pyqtSignal(str)
    colorChanged = pyqtSignal(QColor)
    widthChanged = pyqtSignal(int)
    actionTriggered = pyqtSignal(str)
    geometryEdited = pyqtSignal(int, int, int, int)
    ratioChanged = pyqtSignal(float)
    beautifyChanged = pyqtSignal(dict)

    def __init__(self, parent, color, width, tools=TOOLS, actions=ACTIONS, beautify=None):
        super().__init__(parent)
        self.setObjectName('screenshotToolbar')
        self.setAttribute(Qt.WA_NoMousePropagation, True)
        self.setCursor(Qt.ArrowCursor)
        _theme.bind_style(self, TOOLBAR_STYLE)
        self._tool = ''
        self._selected_kind = ''
        self._beautify = normalize(beautify)
        self._color_buttons, self._width_buttons, self._tool_buttons, self._action_buttons = [], [], {}, {}
        layout = QVBoxLayout(self)
        layout.setContentsMargins(6, 6, 6, 6)
        layout.setSpacing(5)

        self._options = QWidget(self)
        options_layout = QHBoxLayout(self._options)
        options_layout.setContentsMargins(0, 0, 0, 0)
        options_layout.setSpacing(4)
        self._colors_box = QWidget(self._options)
        colors_layout = QHBoxLayout(self._colors_box)
        colors_layout.setContentsMargins(0, 0, 0, 0)
        colors_layout.setSpacing(4)
        for value in PALETTE:
            button = self._plain_button(checkable=True)
            button.setFixedSize(22, 22)
            button.setAccessibleName(value)
            button.setStyleSheet(f"QToolButton {{ background: {value}; border: 1px solid #909090; border-radius: 11px; }}"
                                 "QToolButton:hover { border: 1px solid #2f8cff; }"
                                 "QToolButton:checked { border: 2px solid #2f8cff; }")
            button.setChecked(value.lower() == QColor(color).name().lower())
            button.clicked.connect(lambda _checked, v=value: self._pick_color(v))
            self._color_buttons.append(button)
            colors_layout.addWidget(button)
        options_layout.addWidget(self._colors_box)
        options_layout.addSpacing(6)
        self._widths_box = QWidget(self._options)
        widths_layout = QHBoxLayout(self._widths_box)
        widths_layout.setContentsMargins(0, 0, 0, 0)
        widths_layout.setSpacing(2)
        for icon, value, label in (('dot_s', WIDTHS[0], '细'), ('dot_m', WIDTHS[1], '中'), ('dot_l', WIDTHS[2], '粗')):
            button = self._icon_button(icon, label, checkable=True)
            button.setChecked(value == width)
            button.clicked.connect(lambda _checked, v=value: self._pick_width(v))
            self._width_buttons.append(button)
            widths_layout.addWidget(button)
        options_layout.addWidget(self._widths_box)
        options_layout.addStretch(1)
        layout.addWidget(self._options)

        self._geometry_panel = QWidget(self)
        geometry_layout = QHBoxLayout(self._geometry_panel)
        geometry_layout.setContentsMargins(0, 0, 0, 0)
        geometry_layout.setSpacing(4)
        self._geometry_spins = {}
        for key in ('x', 'y', 'w', 'h'):
            label = QLabel(key.upper(), self._geometry_panel)
            spin = _GeometrySpin(self._geometry_panel)
            spin.setRange(0, 99999)
            spin.setFixedWidth(66)
            spin.setKeyboardTracking(False)
            spin.setButtonSymbols(QSpinBox.NoButtons)
            spin.setAccessibleName(tr("选区") + ' ' + key.upper())
            spin.valueChanged.connect(self._emit_geometry)
            self._geometry_spins[key] = spin
            geometry_layout.addWidget(label)
            geometry_layout.addWidget(spin)
        self._ratio = QComboBox(self._geometry_panel)
        for label, value in RATIOS:
            self._ratio.addItem(tr(label) if label == '自由' else label, value)
        self._ratio.setAccessibleName(tr("比例"))
        self._ratio.currentIndexChanged.connect(lambda _index: self.ratioChanged.emit(self._ratio.currentData()))
        geometry_layout.addWidget(self._ratio)
        geometry_layout.addStretch(1)
        layout.addWidget(self._geometry_panel)
        self._geometry_panel.setVisible(False)

        self._beautify_panel = QWidget(self)
        beautify_layout = QHBoxLayout(self._beautify_panel)
        beautify_layout.setContentsMargins(0, 0, 0, 0)
        beautify_layout.setSpacing(10)
        self._beautify_boxes = {}
        for key, label in (('padding', '留白'), ('round', '圆角'), ('shadow', '阴影'), ('border', '描边')):
            box = QCheckBox(tr(label), self._beautify_panel)
            box.setChecked(self._beautify[key])
            box.toggled.connect(lambda _checked: self._emit_beautify())
            self._beautify_boxes[key] = box
            beautify_layout.addWidget(box)
        beautify_layout.addStretch(1)
        layout.addWidget(self._beautify_panel)
        self._beautify_panel.setVisible(False)

        tool_row = QHBoxLayout()
        tool_row.setSpacing(2)
        for name, icon, label in tools:
            button = self._icon_button(icon, label, checkable=True)
            button.clicked.connect(lambda checked, n=name: self._pick_tool(n, checked))
            self._tool_buttons[name] = button
            tool_row.addWidget(button)
        tool_row.addWidget(self._separator())
        action_row = QHBoxLayout()
        action_row.setSpacing(2)
        for name, icon, label in actions:
            checkable = name in CHECKABLE_ACTIONS
            button = self._icon_button(icon, label, checkable=checkable)
            if name == 'beautify':
                button.setChecked(self._beautify['enabled'])
            button.clicked.connect(lambda checked, n=name: self._action(n, checked))
            self._action_buttons[name] = button
            (tool_row if name in INLINE_ACTIONS else action_row).addWidget(button)
        tool_row.addStretch(1)
        layout.addLayout(tool_row)
        if any(name not in INLINE_ACTIONS for name, _icon, _label in actions):
            layout.addLayout(action_row)
        for name in INLINE_ACTIONS:
            if name in self._action_buttons:
                self._action_buttons[name].setEnabled(False)
        self._options.setVisible(False)
        self._beautify_panel.setVisible(self._beautify['enabled'] and 'beautify' in self._action_buttons)
        self.adjustSize()

    # -- 构建辅助
    def _plain_button(self, checkable=False):
        button = QToolButton(self)
        button.setCheckable(checkable)
        button.setFocusPolicy(Qt.NoFocus)
        return button

    def _icon_button(self, icon_name, label, checkable=False):
        button = self._plain_button(checkable)
        button.setProperty('captureIcon', icon_name)
        _refresh_capture_icon(button)
        button.setIconSize(QSize(ICON, ICON))
        button.setFixedSize(BUTTON, BUTTON)
        text = tr(label)
        button.setToolTip(text)
        button.setAccessibleName(text)
        return button

    def _separator(self):
        line = QFrame(self)
        line.setObjectName('toolbarSeparator')
        line.setFixedSize(1, 20)
        return line

    # -- 交互
    def _action(self, name, checked):
        if name == 'geometry':
            self._geometry_panel.setVisible(checked)
            self.adjustSize()
            self.actionTriggered.emit(name)
            return
        if name == 'beautify':
            self._beautify['enabled'] = checked
            self._beautify_panel.setVisible(checked)
            self.adjustSize()
            self.beautifyChanged.emit(dict(self._beautify))
            self.actionTriggered.emit(name)
            return
        self.actionTriggered.emit(name)

    def _emit_beautify(self):
        for key, box in self._beautify_boxes.items():
            self._beautify[key] = box.isChecked()
        self.beautifyChanged.emit(dict(self._beautify))

    def _emit_geometry(self, _value=0):
        if self._geometry_spins['x'].signalsBlocked():
            return
        self.geometryEdited.emit(*(self._geometry_spins[key].value() for key in ('x', 'y', 'w', 'h')))

    def _refresh_options(self):
        kind = self._tool or self._selected_kind
        show = bool(kind) and kind != 'eraser'
        self._options.setVisible(show)
        self._colors_box.setVisible(kind not in EFFECT_KINDS)
        self.adjustSize()

    def _pick_tool(self, name, checked):
        for other, button in self._tool_buttons.items():
            button.setChecked(checked and other == name)
        self._tool = name if checked else ''
        self._refresh_options()
        self.toolChanged.emit(self._tool)

    def _pick_color(self, value):
        for button, candidate in zip(self._color_buttons, PALETTE):
            button.setChecked(candidate == value)
        self.colorChanged.emit(QColor(value))

    def _pick_width(self, value):
        for button, candidate in zip(self._width_buttons, WIDTHS):
            button.setChecked(candidate == value)
        self.widthChanged.emit(value)

    # -- 外部同步
    def set_history(self, can_undo, can_redo):
        if 'undo' in self._action_buttons:
            self._action_buttons['undo'].setEnabled(bool(can_undo))
        if 'redo' in self._action_buttons:
            self._action_buttons['redo'].setEnabled(bool(can_redo))

    def set_can_undo(self, enabled):
        self.set_history(enabled, self._action_buttons['redo'].isEnabled() if 'redo' in self._action_buttons else False)

    def set_selected_kind(self, kind, color=None, width=None):
        self._selected_kind = kind or ''
        if kind:
            if color is not None:
                for button, candidate in zip(self._color_buttons, PALETTE):
                    button.setChecked(candidate.lower() == QColor(color).name().lower())
            if width is not None:
                for button, candidate in zip(self._width_buttons, WIDTHS):
                    button.setChecked(candidate == width)
        self._refresh_options()

    def clear_tool(self):
        for button in self._tool_buttons.values():
            button.setChecked(False)
        self._tool = ''
        self._refresh_options()

    def set_geometry(self, x, y, w, h, max_w, max_h):
        values = {'x': (x, max_w), 'y': (y, max_h), 'w': (w, max_w), 'h': (h, max_h)}
        for key, (value, maximum) in values.items():
            spin = self._geometry_spins[key]
            spin.blockSignals(True)
            spin.setMaximum(max(1, maximum))
            spin.setValue(value)
            spin.blockSignals(False)

    def set_beautify(self, options):
        self._beautify = normalize(options)
        for key, box in self._beautify_boxes.items():
            box.blockSignals(True)
            box.setChecked(self._beautify[key])
            box.blockSignals(False)
        if 'beautify' in self._action_buttons:
            self._action_buttons['beautify'].setChecked(self._beautify['enabled'])
            self._beautify_panel.setVisible(self._beautify['enabled'])
        self.adjustSize()

    @property
    def geometry_visible(self):
        return self._geometry_panel.isVisible() or not self._geometry_panel.isHidden()

    def ratio(self):
        return self._ratio.currentData() or 0.0
