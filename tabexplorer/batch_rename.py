"""批量重命名：查找替换（可选正则）、大小写转换、编号模板，带逐行实时预览。"""

import ntpath
import re

from PyQt5.QtCore import Qt, QTimer
from PyQt5.QtGui import QColor
from PyQt5.QtWidgets import (
    QCheckBox, QComboBox, QDialog, QDialogButtonBox, QFormLayout, QFrame, QHBoxLayout, QHeaderView, QLabel, QLineEdit,
    QPushButton, QSpinBox, QTreeWidget, QTreeWidgetItem, QVBoxLayout,
)

from . import theme as _theme
from .i18n import tr

_RESERVED_NAMES = ({'CON', 'PRN', 'AUX', 'NUL'}
                   | {f'{prefix}{number}' for prefix in ('COM', 'LPT') for number in range(1, 10)})
CASE_MODES = (('keep', '大小写不变'), ('lower', '全部小写'), ('upper', '全部大写'), ('title', '单词首字母大写'))
_TEMPLATE_FIELD = re.compile(r'\{(name|ext|n)(?::(\d{1,2}))?\}')


def invalid_name_reason(name):
    """返回 Windows 不允许的文件名原因；合法时返回空字符串。"""
    if (not name or name in ('.', '..') or name.endswith((' ', '.'))
            or any(character in '<>:"/\\|?*' or ord(character) < 32 for character in name)
            or name.split('.')[0].upper() in _RESERVED_NAMES):
        return tr("非法文件名: ") + name
    return ''


def _apply_template(template, stem, ext, number):
    def field(match):
        key, width = match.group(1), match.group(2)
        if key == 'n':
            return str(number).zfill(int(width)) if width else str(number)
        return stem if key == 'name' else ext
    return _TEMPLATE_FIELD.sub(field, template)


def _apply_case(stem, mode):
    if mode == 'lower':
        return stem.lower()
    if mode == 'upper':
        return stem.upper()
    if mode == 'title':
        return re.sub(r'[^\W_]+', lambda match: match.group(0)[:1].upper() + match.group(0)[1:].lower(), stem)
    return stem


def build_rename_rows(paths, find_text='', replacement='', use_regex=False, match_case=True,
                      case_mode='keep', template='', start=1):
    """按文件名排序生成 [(来源, 目标, 错误)]；未变化的项目目标为空。

    处理顺序：查找替换（作用于整个文件名）→ 大小写（仅主文件名）→ 编号模板。
    模板可用 {name}、{ext}（含点号）、{n} 或 {n:3}（3 位补零）。"""
    if use_regex and find_text:
        pattern = re.compile(find_text, 0 if match_case else re.IGNORECASE)
    elif find_text:
        pattern = re.compile(re.escape(find_text), 0 if match_case else re.IGNORECASE)
    else:
        pattern = None
    ordered = sorted(paths, key=lambda path: ntpath.basename(path).casefold())
    sources = {ntpath.normcase(ntpath.abspath(path)) for path in ordered}
    rows, seen = [], {}
    for offset, source in enumerate(ordered):
        old_name = ntpath.basename(source)
        name = pattern.sub(lambda match: match.expand(replacement) if use_regex else replacement,
                           old_name) if pattern else old_name
        stem, ext = ntpath.splitext(name)
        stem = _apply_case(stem, case_mode)
        if template:
            name = _apply_template(template, stem, ext, start + offset)
        else:
            name = stem + ext
        if name == old_name:
            rows.append([source, '', ''])
            continue
        target = ntpath.join(ntpath.dirname(source), name)
        normalized = ntpath.normcase(ntpath.abspath(target))
        error = invalid_name_reason(name)
        own = normalized == ntpath.normcase(ntpath.abspath(source))
        if not error and not own and normalized in sources:
            error = tr("重命名目标冲突: ") + target
        if not error and normalized in seen:
            error = tr("重命名目标冲突: ") + target
            rows[seen[normalized]][2] = rows[seen[normalized]][2] or error
        seen.setdefault(normalized, len(rows))
        rows.append([source, target, error])
    return [tuple(row) for row in rows]


def plan_from_rows(rows):
    """全部合法时返回 {来源: 目标}；否则抛出第一个错误。"""
    for _source, _target, error in rows:
        if error:
            raise ValueError(error)
    return {source: target for source, target, _error in rows if target}


class BatchRenameDialog(QDialog):
    """批量重命名设置与预览；接受后 plan() 返回待执行的重命名映射。"""

    def __init__(self, paths, parent=None):
        super().__init__(parent)
        self.paths = list(paths)
        self.rows = []
        self.setWindowTitle(tr("批量重命名"))
        self.resize(860, 560)
        _theme.bind_style(self, _theme.DIALOG_CSS)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(10)

        # 规则配置卡片
        card = QFrame(self)
        card.setObjectName('tabexCard')
        card_layout = QVBoxLayout(card)
        card_layout.setContentsMargins(14, 12, 14, 12)
        card_layout.setSpacing(8)
        form = QFormLayout()
        form.setHorizontalSpacing(12)
        form.setVerticalSpacing(8)
        self.find_edit = QLineEdit(card)
        self.find_edit.setClearButtonEnabled(True)
        self.find_edit.setPlaceholderText(tr("留空则不替换"))
        self.replace_edit = QLineEdit(card)
        self.replace_edit.setClearButtonEnabled(True)
        self.replace_edit.setPlaceholderText(tr("正则模式下可用 \\1 引用分组"))
        form.addRow(tr("查找"), self.find_edit)
        form.addRow(tr("替换为"), self.replace_edit)
        options = QHBoxLayout()
        options.setSpacing(14)
        self.regex_check = QCheckBox(tr("正则表达式"), card)
        self.case_check = QCheckBox(tr("区分大小写"), card)
        self.case_check.setChecked(True)
        self.case_combo = QComboBox(card)
        for value, label in CASE_MODES:
            self.case_combo.addItem(tr(label), value)
        options.addWidget(self.regex_check)
        options.addWidget(self.case_check)
        options.addStretch(1)
        options.addWidget(QLabel(tr("主文件名"), card))
        options.addWidget(self.case_combo)
        form.addRow('', options)
        numbering = QHBoxLayout()
        numbering.setSpacing(8)
        self.template_edit = QLineEdit(card)
        self.template_edit.setClearButtonEnabled(True)
        self.template_edit.setPlaceholderText(tr("例如 {name}_{n:3}{ext}；留空则不使用模板"))
        self.template_edit.setToolTip(tr("{name} 主文件名，{ext} 扩展名（含点），{n} 序号，{n:3} 补零到 3 位"))
        self.start_spin = QSpinBox(card)
        self.start_spin.setRange(0, 999999)
        self.start_spin.setValue(1)
        self.start_spin.setMinimumWidth(84)
        numbering.addWidget(self.template_edit, 1)
        numbering.addWidget(QLabel(tr("起始序号"), card))
        numbering.addWidget(self.start_spin)
        form.addRow(tr("新名称模板"), numbering)
        card_layout.addLayout(form)

        # 一键常用规则胶囊
        presets_row = QHBoxLayout()
        presets_row.setSpacing(6)
        presets_lbl = QLabel(tr("快捷预设:"), card)
        presets_lbl.setObjectName('tabexMutedLabel')
        presets_row.addWidget(presets_lbl)
        for chip_label, preset_fn in (
                (tr("序号前缀"), lambda: self.apply_preset('prefix_num')),
                (tr("序号后缀"), lambda: self.apply_preset('suffix_num')),
                (tr("空格转下划线"), lambda: self.apply_preset('space_to_underscore')),
                (tr("全部小写"), lambda: self.apply_preset('lower')),
                (tr("重置规则"), lambda: self.apply_preset('reset'))):
            chip = QPushButton(chip_label, card)
            chip.setObjectName('tabexChipBtn')
            chip.clicked.connect(preset_fn)
            presets_row.addWidget(chip)
        presets_row.addStretch(1)
        card_layout.addLayout(presets_row)
        layout.addWidget(card)

        self.table = QTreeWidget(self)
        self.table.setHeaderLabels([tr("原名称"), tr("新名称"), tr("状态")])
        self.table.setRootIsDecorated(False)
        self.table.setUniformRowHeights(True)
        self.table.setAlternatingRowColors(True)
        self.table.header().setSectionResizeMode(0, QHeaderView.Stretch)
        self.table.header().setSectionResizeMode(1, QHeaderView.Stretch)
        self.table.header().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        layout.addWidget(self.table, 1)

        footer = QHBoxLayout()
        self.summary = QLabel(self)
        self.summary.setObjectName('tabexMutedLabel')
        footer.addWidget(self.summary, 1)
        self.buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel, self)
        ok_btn = self.buttons.button(QDialogButtonBox.Ok)
        ok_btn.setText(tr("重命名"))
        ok_btn.setDefault(True)
        ok_btn.setMinimumWidth(88)
        self.buttons.button(QDialogButtonBox.Cancel).setText(tr("取消"))
        self.buttons.accepted.connect(self.accept)
        self.buttons.rejected.connect(self.reject)
        footer.addWidget(self.buttons)
        layout.addLayout(footer)

        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.setInterval(120)
        self._timer.timeout.connect(self.refresh_preview)
        for widget in (self.find_edit, self.replace_edit, self.template_edit):
            widget.textChanged.connect(self._timer.start)
        for widget in (self.regex_check, self.case_check):
            widget.toggled.connect(self._timer.start)
        self.case_combo.currentIndexChanged.connect(self._timer.start)
        self.start_spin.valueChanged.connect(self._timer.start)
        self.refresh_preview()

    def apply_preset(self, preset_id):
        """一键填入常见批量重命名模式并刷新预览。"""
        if preset_id == 'prefix_num':
            self.template_edit.setText('{n:3}_{name}{ext}')
        elif preset_id == 'suffix_num':
            self.template_edit.setText('{name}_{n:3}{ext}')
        elif preset_id == 'space_to_underscore':
            self.regex_check.setChecked(False)
            self.find_edit.setText(' ')
            self.replace_edit.setText('_')
        elif preset_id == 'lower':
            idx = self.case_combo.findData('lower')
            if idx >= 0:
                self.case_combo.setCurrentIndex(idx)
        elif preset_id == 'reset':
            self.find_edit.clear()
            self.replace_edit.clear()
            self.template_edit.clear()
            self.regex_check.setChecked(False)
            self.case_check.setChecked(True)
            self.case_combo.setCurrentIndex(0)
            self.start_spin.setValue(1)
        self._timer.stop()
        self.refresh_preview()

    def options(self):
        return dict(find_text=self.find_edit.text(), replacement=self.replace_edit.text(),
                    use_regex=self.regex_check.isChecked(), match_case=self.case_check.isChecked(),
                    case_mode=self.case_combo.currentData(), template=self.template_edit.text(),
                    start=self.start_spin.value())

    def refresh_preview(self):
        self.table.clear()
        ok_button = self.buttons.button(QDialogButtonBox.Ok)
        try:
            self.rows = build_rename_rows(self.paths, **self.options())
        except (re.error, IndexError) as error:
            self.rows = []
            self.summary.setText(tr("正则表达式无效") + f': {error}')
            ok_button.setEnabled(False)
            return
        error_color = QColor(_theme.fg('#d13438'))
        ok_color = QColor(_theme.fg('#16a34a'))
        muted_color = _theme.qcolor('fg-muted')
        changed = errors = 0
        for source, target, error in self.rows:
            item = QTreeWidgetItem([ntpath.basename(source), ntpath.basename(target) if target else '',
                                    error or (tr("将重命名") if target else tr("无变化"))])
            item.setToolTip(0, source)
            if error:
                errors += 1
                for column in range(3):
                    item.setForeground(column, error_color)
            elif target:
                changed += 1
                item.setForeground(2, ok_color)
            else:
                item.setForeground(2, muted_color)
            self.table.addTopLevelItem(item)
        self.summary.setText(tr("共 {} 项：将重命名 {} 项，错误 {} 项").format(len(self.rows), changed, errors))
        ok_button.setEnabled(changed > 0 and errors == 0)

    def accept(self):
        # 预览有防抖延迟：确认前按当前输入重新计算，避免执行用户没看到的旧计划。
        self._timer.stop()
        self.refresh_preview()
        if any(error for _source, _target, error in self.rows) or not any(t for _s, t, _e in self.rows):
            return
        super().accept()

    def plan(self):
        return plan_from_rows(self.rows)
