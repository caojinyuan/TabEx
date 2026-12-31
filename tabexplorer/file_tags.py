"""Path-based color labels kept in TabEx, without modifying the tagged files."""

import os

from PyQt5.QtCore import Qt
from PyQt5.QtGui import QColor, QIcon, QPixmap
from PyQt5.QtWidgets import (
    QAbstractItemView, QComboBox, QDialog, QHBoxLayout, QHeaderView, QLabel, QLineEdit,
    QPushButton, QTreeWidget, QTreeWidgetItem, QVBoxLayout,
)

from . import theme
from .i18n import tr


COLORS = {
    'red': ('红色', '#DC4551'), 'yellow': ('黄色', '#E9A514'), 'green': ('绿色', '#149B68'),
    'blue': ('蓝色', '#3385DC'), 'purple': ('紫色', '#9257D6'),
}


def tag_icon(color):
    pixmap = QPixmap(12, 12)
    pixmap.fill(QColor(COLORS[color][1]))
    return QIcon(pixmap)


def tagged_paths(config):
    tags = config.get('file_color_tags', {})
    if not isinstance(tags, dict):
        return {}
    return {os.path.normcase(os.path.normpath(path)): (path, color)
            for path, color in tags.items() if isinstance(path, str) and os.path.isabs(path)
            and isinstance(color, str) and color in COLORS}


class FileTagsDialog(QDialog):
    def __init__(self, owner, paths):
        super().__init__(owner)
        self.setWindowTitle(tr("文件颜色标签"))
        self.resize(760, 470)
        theme.bind_style(self, theme.DIALOG_CSS)
        self.paths = [os.path.normpath(p) for p in paths if os.path.isabs(p)]
        layout = QVBoxLayout(self)
        row = QHBoxLayout()
        self.filter_color = QComboBox()
        self.filter_color.addItem(tr("全部颜色"), '')
        self.filter_text = QLineEdit()
        self.filter_text.setPlaceholderText(tr("按名称或路径筛选，双击定位"))
        self.filter_text.setClearButtonEnabled(True)
        row.addWidget(self.filter_color)
        row.addWidget(self.filter_text, 1)
        layout.addLayout(row)
        self.table = QTreeWidget()
        self.table.setHeaderLabels([tr("颜色"), tr("名称"), tr("路径")])
        self.table.setRootIsDecorated(False)
        self.table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.table.header().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.table.setColumnWidth(1, 180)
        self.table.itemDoubleClicked.connect(self._locate)
        layout.addWidget(self.table)
        self.target = QLabel()
        self.target.setWordWrap(True)
        layout.addWidget(self.target)
        actions = QHBoxLayout()
        self.color = QComboBox()
        for key, (label, _) in COLORS.items():
            for combo in (self.color, self.filter_color):
                combo.addItem(tag_icon(key), tr(label), key)
        actions.addWidget(self.color)
        self.apply_button = QPushButton(tr("应用颜色"))
        self.apply_button.clicked.connect(lambda: self._apply(self.color.currentData()))
        actions.addWidget(self.apply_button)
        self.remove_button = QPushButton(tr("移除颜色"))
        self.remove_button.clicked.connect(lambda: self._apply(''))
        actions.addWidget(self.remove_button)
        actions.addStretch()
        close = QPushButton(tr("关闭"))
        close.clicked.connect(self.accept)
        close.setDefault(True)
        actions.addWidget(close)
        layout.addLayout(actions)
        self.filter_color.currentIndexChanged.connect(self._refresh)
        self.filter_text.textChanged.connect(self._refresh)
        self.table.itemSelectionChanged.connect(self._update_target)
        self._refresh()

    def _refresh(self):
        self.table.clear()
        color_filter = self.filter_color.currentData()
        text = self.filter_text.text().strip().casefold()
        for path, color in tagged_paths(self.parent().config).values():
            if (color_filter and color_filter != color) or text not in path.casefold():
                continue
            item = QTreeWidgetItem([tr(COLORS[color][0]), os.path.basename(path) or path, path])
            item.setIcon(0, tag_icon(color))
            item.setToolTip(2, path)
            self.table.addTopLevelItem(item)
        self._update_target()

    def _targets(self):
        return [item.text(2) for item in self.table.selectedItems()] or self.paths

    def _update_target(self):
        paths = self._targets()
        self.apply_button.setEnabled(bool(paths))
        self.remove_button.setEnabled(bool(paths))
        if paths:
            source = tr("列表选中") if self.table.selectedItems() else tr("打开窗口时选中")
            self.target.setTextFormat(Qt.PlainText)
            self.target.setText(tr("{}：{} 项 · {}").format(source, len(paths), os.path.basename(paths[0]) or paths[0]))
            self.target.setToolTip('\n'.join(paths[:10]))
        else:
            self.target.setText(tr("请在文件面板或搜索结果中选中项目后打开，或选择列表中的标签。"))
            self.target.setToolTip('')

    def _apply(self, color):
        owner = self.parent()
        tags = tagged_paths(owner.config)
        for path in self._targets():
            key = os.path.normcase(path)
            if color:
                tags[key] = (path, color)
            else:
                tags.pop(key, None)
        owner.config['file_color_tags'] = dict(tags.values())
        owner.save_config(immediate=True)
        self._refresh()
        for dialog in getattr(owner, 'search_dialogs', ()):
            dialog.refresh_file_tags()

    def _locate(self, item, _column):
        folder, name = os.path.split(item.text(2))
        self.accept()
        owner = self.parent()
        owner.add_new_tab(folder, select_file=name, target_tabwidget=owner.get_active_group_tabwidget())
