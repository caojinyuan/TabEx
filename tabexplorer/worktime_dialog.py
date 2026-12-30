"""工时记录窗口：今天的下班时间、日历与列表查询、手动修正、规则和保存设置，以及下班提醒弹窗。

TabEx 主窗口和托盘进程共用。
"""

import os
from datetime import date

from PyQt5.QtCore import QDate, QLocale, QRectF, Qt, QTime, QTimer, QUrl, pyqtSignal
from PyQt5.QtGui import QBrush, QColor, QDesktopServices, QFont, QPainter, QPen, QTextCharFormat
from PyQt5.QtWidgets import (
    QApplication, QButtonGroup, QCalendarWidget, QCheckBox, QComboBox, QDateEdit, QDialog, QDialogButtonBox,
    QDoubleSpinBox, QFileDialog, QFormLayout, QFrame, QGroupBox, QHBoxLayout, QHeaderView, QLabel, QLineEdit, QMenu,
    QMessageBox, QProgressBar, QPushButton, QSpinBox, QStackedWidget, QTimeEdit, QTreeWidget, QTreeWidgetItem,
    QVBoxLayout, QWidget,
)

from . import i18n
from . import theme as _theme
from . import worktime, worktime_report
from .debuglog import debug_print
from .i18n import tr
from .worktime_report import (
    STATUS_COLUMN, clock_text, day_type_text, duration_text, headers, month_rows, remaining_minutes, rule_text, status_labels,
    weekday_text,
)

_CSS = _theme.DIALOG_CSS + """
QLabel#worktimeValue { color: @fg; font-size: 16pt; font-weight: 500; }
QLabel#worktimeAccent { color: @link-fg; font-family: "Segoe UI Semibold"; font-size: 21pt; }
QLabel#worktimeTitle { color: @fg; font-size: 12pt; font-weight: 600; }
QProgressBar#worktimeProgress { background: @chrome-border; border: none; border-radius: 3px; max-height: 6px; min-height: 6px; }
QProgressBar#worktimeProgress::chunk { background: @button-bg; border-radius: 3px; }
QPushButton#worktimeView { padding: 5px 12px; }
QPushButton#worktimeView:checked { background: @button-bg; color: @button-fg; border-color: @button-bg; }
QPushButton#worktimeMore { padding-right: 26px; }
QPushButton#tabexPrimaryBtn:disabled { background: @palette-button; color: @fg-disabled; border-color: @chrome-border; }
QPushButton#worktimeMore::menu-indicator { image: url(@ui-chevron-down-url); width: 9px; height: 9px;
    subcontrol-origin: padding; subcontrol-position: center right; right: 9px; }
QTimeEdit, QDateEdit {
    background-color: @input-bg; color: @input-fg; border: 1px solid @input-border; border-radius: 8px;
    padding: 4px 10px; min-height: 20px;
}
QTimeEdit:focus, QDateEdit:focus { border: 1.5px solid @focus-border; }
QTimeEdit:disabled { color: @fg-disabled; }
QTimeEdit::up-button, QTimeEdit::down-button { width: 18px; border: none; background: transparent; }
QTimeEdit::up-arrow { image: url(@ui-chevron-up-url); width: 9px; height: 9px; }
QTimeEdit::down-arrow, QDateEdit::down-arrow { image: url(@ui-chevron-down-url); width: 9px; height: 9px; }
QDateEdit::drop-down { width: 22px; border: none; background: transparent; }
"""


def _status_color(status):
    if status in (worktime.ACTIVE, worktime.WEEKEND, worktime.OFF):
        return _theme.color('link-fg' if status == worktime.ACTIVE else 'fg-muted')
    return _theme.fg({worktime.DONE: '#15803D', worktime.SHORT: '#DC2626',
                      worktime.HOLIDAY: '#BE185D'}.get(status, '#B45309'))


def open_month_report(parent, store, month, now):
    """生成某月月报并用默认浏览器打开。"""
    from .worktime_month import save_month
    try:
        path = save_month(store, *month, now)
    except OSError as error:
        debug_print(f'[WorkTime] month report failed: {error}')
        QMessageBox.warning(parent, tr('工时月报'), tr('无法生成月报：{}').format(error))
        return False
    return QDesktopServices.openUrl(QUrl.fromLocalFile(path))


class DayEditor(QDialog):
    """补记或修正某一天。自动记录保留，修正可随时撤回。"""

    def __init__(self, parent, data, now, day=None, *, leave_only=False):
        super().__init__(parent)
        self.data, self.now, self.day = data, now, day
        self.leave_only = leave_only
        self.setWindowTitle(tr('修改记录') if day is not None and data.record(day) else tr('补记'))
        if leave_only:
            self.setWindowTitle(tr('登记请假'))
        self.setMinimumWidth(380)
        _theme.bind_style(self, _CSS)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 16, 18, 16)
        layout.setSpacing(12)
        form = QFormLayout()
        form.setHorizontalSpacing(14)
        form.setVerticalSpacing(10)
        layout.addLayout(form)

        today = worktime.work_date(now)
        shown = day or today
        self.date_edit = QDateEdit(QDate(shown.year, shown.month, shown.day), self)
        self.date_edit.setDisplayFormat('yyyy-MM-dd')
        self.date_edit.setCalendarPopup(True)
        if not leave_only:
            self.date_edit.setMaximumDate(QDate(today.year, today.month, today.day))
        self.date_edit.setEnabled(day is None)
        form.addRow(tr('日期'), self.date_edit)
        self.kind_combo = QComboBox(self)
        for text, kind in ((tr('自动（按节假日安排）'), ''), (tr('上班（含调休）'), worktime.WORK),
                           (tr('非工作日'), worktime.OFF)):
            self.kind_combo.addItem(text, kind)
        if not leave_only:
            form.addRow(tr('当天类型'), self.kind_combo)
        else:
            self.kind_combo.hide()

        self.first_edit = QTimeEdit(QTime(8, 30), self)
        self.first_edit.setDisplayFormat('HH:mm')
        self.first_edit.setMinimumTime(QTime(worktime.DAY_START_HOUR, 0))
        self.last_check = QCheckBox(tr('手动填写'), self)
        self.last_edit = QTimeEdit(QTime(17, 0), self)
        self.last_edit.setDisplayFormat('HH:mm')
        self.last_edit.setToolTip(tr('03:00 之前按次日凌晨计算'))
        last_row = QHBoxLayout()
        last_row.addWidget(self.last_edit, 1)
        last_row.addWidget(self.last_check)
        if not leave_only:
            form.addRow(tr('上班时间'), self.first_edit)
            form.addRow(tr('离开时间'), last_row)
        else:
            for widget in (self.first_edit, self.last_edit, self.last_check):
                widget.hide()
        self.full_check = QCheckBox(tr('全天请假'), self)
        form.addRow('', self.full_check)
        self.leave_spin = QDoubleSpinBox(self)
        self.leave_spin.setDecimals(0)
        self.leave_spin.setRange(0, data.rules_for(shown)['work_minutes'] // worktime.LEAVE_UNIT)
        self.leave_spin.setSuffix(tr(' 小时'))
        self.leave_spin.setToolTip(tr('已在考勤系统请过的假，可抵扣工时和核心时间'))
        self.leave_type_combo = QComboBox(self)
        for kind, text in worktime_report.leave_type_labels().items():
            self.leave_type_combo.addItem(text, kind)
        leave_row = QHBoxLayout()
        leave_row.addWidget(self.leave_spin, 1)
        leave_row.addWidget(self.leave_type_combo)
        form.addRow(tr('已请假'), leave_row)
        self.note_edit = QLineEdit(self)
        self.note_edit.setMaxLength(200)
        self.note_edit.setPlaceholderText(tr('例如：外出、请假半天'))
        if not leave_only:
            form.addRow(tr('备注'), self.note_edit)
        else:
            self.note_edit.hide()
        self.leave_hint = QLabel(tr('全天请假只计假期，不计工时或加班。原始记录保留。'), self)
        self.leave_hint.setWordWrap(True)
        layout.addWidget(self.leave_hint)

        self.error_label = QLabel(self)
        self.error_label.setWordWrap(True)
        _theme.bind_style(self.error_label, 'QLabel { color: #DC2626; }')
        self.error_label.hide()
        layout.addWidget(self.error_label)

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel, self)
        buttons.button(QDialogButtonBox.Save).setDefault(True)
        buttons.accepted.connect(self._save)
        buttons.rejected.connect(self.reject)
        self.restore_button = QPushButton(tr('恢复自动记录'), self)
        self.restore_button.setAutoDefault(False)
        self.restore_button.clicked.connect(self._restore)
        buttons.addButton(self.restore_button, QDialogButtonBox.ResetRole)
        layout.addWidget(buttons)

        self.last_check.toggled.connect(self._update_fields)
        self.kind_combo.currentIndexChanged.connect(self._update_fields)
        self.full_check.toggled.connect(self._toggle_full)
        self.leave_spin.valueChanged.connect(self._hours_changed)
        self.date_edit.dateChanged.connect(self._load_day)
        self.values = None
        self._load_day()

    def _selected_day(self):
        return self.date_edit.date().toPyDate()

    def _load_day(self):
        day = self._selected_day()
        record = self.data.record(day)
        automatic_first, automatic_last = self.data.automatic(day)
        entry = self.data.raw['days'].get(day.isoformat())
        manual_last = isinstance(entry, dict) and 'manual_last' in entry
        first, last = self.data.manual(day)
        first, last = first or automatic_first, last or automatic_last
        self.first_edit.setTime(QTime(first.hour, first.minute) if first else QTime(8, 30))
        self.last_edit.setTime(QTime(last.hour, last.minute) if last else QTime(17, 0))
        self.note_edit.setText(entry.get('note', '') if isinstance(entry, dict) else '')
        self.work_minutes = self.data.rules_for(day)['work_minutes']
        self.leave_spin.setMaximum(self.work_minutes // worktime.LEAVE_UNIT)
        self.full_check.setChecked(self.data.full_day(day))
        self.leave_spin.setValue(self.data.leave(day) / worktime.LEAVE_UNIT)
        self.leave_type_combo.setCurrentIndex(max(0, self.leave_type_combo.findData(self.data.leave_type(day))))
        self.kind_combo.setCurrentIndex(self.kind_combo.findData(self.data.kind(day)))
        self.last_check.setChecked(manual_last or (automatic_last is None and day != worktime.work_date(self.now)))
        self._update_fields()
        self.restore_button.setVisible(bool(not self.leave_only and record and record.manual and automatic_first))

    def _toggle_full(self, checked):
        self.leave_spin.setValue(self.work_minutes // worktime.LEAVE_UNIT if checked else 0)
        self._update_fields()

    def _hours_changed(self, hours):
        if hours * worktime.LEAVE_UNIT >= self.work_minutes:
            self.full_check.setChecked(True)
        self._update_fields()

    def _update_fields(self, *_args):
        """休假当天不需要填写时间；已有的时间记录会保留。"""
        day = self._selected_day()
        kind = self.kind_combo.currentData()
        available = worktime.day_type(day, kind, self.data.holidays.get(day)) == worktime.WORK
        full = available and self.full_check.isChecked()
        working = kind != worktime.OFF and not full
        self.full_check.setEnabled(available)
        self.leave_hint.setVisible(available and full)
        self.first_edit.setEnabled(working)
        self.leave_spin.setEnabled(available and not full)
        self.leave_type_combo.setEnabled(available and (full or self.leave_spin.value() > 0))
        self.last_check.setEnabled(working)
        self.last_edit.setEnabled(working and self.last_check.isChecked())

    def _fail(self, message):
        self.error_label.setText(message)
        self.error_label.show()

    def _save(self):
        day = self._selected_day()
        kind, note = self.kind_combo.currentData(), self.note_edit.text().strip()
        leave = 0
        if worktime.day_type(day, kind, self.data.holidays.get(day)) == worktime.WORK:
            leave = self.work_minutes if self.full_check.isChecked() else round(self.leave_spin.value()) * worktime.LEAVE_UNIT
        leave_type = self.leave_type_combo.currentData() if leave else ''
        if self.leave_only or kind == worktime.OFF or leave == self.work_minutes:
            self.values = day, *self.data.manual(day), note, kind, leave, leave_type
            self.accept()
            return
        automatic_first, _automatic_last = self.data.automatic(day)
        first = worktime.at(day, self.first_edit.time().toString('HH:mm'))
        last = worktime.at(day, self.last_edit.time().toString('HH:mm')) if self.last_check.isChecked() else None
        if first > self.now or (last is not None and last > self.now):
            return self._fail(tr('时间不能晚于现在。'))
        if last is not None and last <= first:
            return self._fail(tr('离开时间必须晚于上班时间。'))
        if automatic_first is not None and first == automatic_first.replace(second=0, microsecond=0):
            first = None
        self.values = day, first, last, note, kind, leave, leave_type
        self.accept()

    def _restore(self):
        day = self._selected_day()
        self.values = (day, None, None, self.note_edit.text().strip(), self.kind_combo.currentData(),
                       self.data.leave(day), self.data.leave_type(day))
        self.accept()


def request_leave(parent, data, now, days, suggested):
    """日历和考勤检查共用请假编辑器，不写入补记窗口的默认上下班时间。"""
    day = days[0]
    dialog = DayEditor(parent, data, now, day, leave_only=True)
    try:
        if len(days) > 1:
            dialog.setWindowTitle(tr('登记请假') + f' · {day:%m-%d} – {days[-1]:%m-%d}')
            dialog.full_check.setChecked(True)
            dialog.full_check.setEnabled(False)
        elif suggested >= dialog.work_minutes:
            dialog.full_check.setChecked(True)
        else:
            dialog.leave_spin.setValue(suggested / worktime.LEAVE_UNIT)
        if dialog.exec_() == QDialog.Accepted:
            return dialog.values[-2:]
        return None
    finally:
        dialog.deleteLater()


class WorkTimeSettingsDialog(QDialog):
    """工时规则与自动保存位置。"""

    def __init__(self, parent, data, default_folder, today=None):
        super().__init__(parent)
        rules, export = data.rules, data.export
        today = today or worktime.work_date(worktime.beijing_now())
        self._default_folder = default_folder
        self.setWindowTitle(tr('工时设置'))
        self.setMinimumWidth(500)
        _theme.bind_style(self, _CSS)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 12, 18, 16)
        layout.setSpacing(12)

        group = QGroupBox(tr('工时规则'), self)
        form = QFormLayout(group)
        form.setHorizontalSpacing(14)
        form.setVerticalSpacing(10)
        self.work_spin = QDoubleSpinBox(self)
        self.work_spin.setRange(0.5, 16)
        self.work_spin.setSingleStep(0.5)
        self.work_spin.setDecimals(1)
        self.work_spin.setSuffix(tr(' 小时'))
        self.work_spin.setValue(rules['work_minutes'] / 60)
        form.addRow(tr('每天工时'), self.work_spin)
        self.lunch_spin = QSpinBox(self)
        self.lunch_spin.setRange(0, 240)
        self.lunch_spin.setSingleStep(5)
        self.lunch_spin.setSuffix(tr(' 分钟'))
        self.lunch_spin.setValue(rules['lunch_minutes'])
        self.lunch_edit = QTimeEdit(QTime.fromString(rules['lunch_start'], 'HH:mm'), self)
        self.lunch_edit.setDisplayFormat('HH:mm')
        self.lunch_edit.setAccessibleName(tr('午休开始'))
        lunch = QHBoxLayout()
        lunch.addWidget(self.lunch_edit, 1)
        lunch.addWidget(self.lunch_spin, 1)
        form.addRow(tr('午休时间'), lunch)
        core = QHBoxLayout()
        self.start_edit, self.end_edit = QTimeEdit(self), QTimeEdit(self)
        for edit, key in ((self.start_edit, 'core_start'), (self.end_edit, 'core_end')):
            edit.setDisplayFormat('HH:mm')
            edit.setTime(QTime.fromString(rules[key], 'HH:mm'))
        core.addWidget(self.start_edit, 1)
        core.addWidget(QLabel('–', self))
        core.addWidget(self.end_edit, 1)
        form.addRow(tr('核心时间'), core)
        self.notify_check = QCheckBox(tr('工时满足后弹窗提醒'), self)
        self.notify_check.setChecked(rules['notify'])
        form.addRow('', self.notify_check)
        self.check_check = QCheckBox(tr('上班时检查考勤，工时不足或迟到早退就提醒'), self)
        self.check_check.setChecked(rules['check'])
        form.addRow('', self.check_check)
        self.url_edit = QLineEdit(data.attendance_url, self)
        self.url_edit.setPlaceholderText('http://')
        form.addRow(tr('考勤系统网址'), self.url_edit)
        self.from_edit = QDateEdit(QDate(today.year, today.month, today.day), self)
        self.from_edit.setDisplayFormat('yyyy-MM-dd')
        self.from_edit.setCalendarPopup(True)
        form.addRow(tr('规则生效日期'), self.from_edit)
        hint = QLabel(tr('工时、午休和核心时间从生效日期起按新规则计算，之前的记录保持原来的结果。'), self)
        hint.setObjectName('tabexMutedLabel')
        hint.setWordWrap(True)
        form.addRow('', hint)
        layout.addWidget(group)

        group = QGroupBox(tr('自动保存到本地'), self)
        box = QVBoxLayout(group)
        box.setSpacing(10)
        formats = QHBoxLayout()
        self.html_check = QCheckBox(tr('HTML 网页'), self)
        self.html_check.setChecked(export['html'])
        self.txt_check = QCheckBox(tr('TXT 文本'), self)
        self.txt_check.setChecked(export['txt'])
        formats.addWidget(self.html_check)
        formats.addSpacing(16)
        formats.addWidget(self.txt_check)
        formats.addStretch(1)
        box.addLayout(formats)
        row = QHBoxLayout()
        self.folder_edit = QLineEdit(export['folder'] or default_folder, self)
        self.folder_edit.setAccessibleName(tr('保存位置'))
        browse = QPushButton(tr('浏览...'), self)
        browse.setAutoDefault(False)
        browse.clicked.connect(self._browse)
        row.addWidget(self.folder_edit, 1)
        row.addWidget(browse)
        box.addLayout(row)
        hint = QLabel(tr('记录变化时自动更新，包含全部历史。更改位置后，原位置的文件会保留。'), self)
        hint.setObjectName('tabexMutedLabel')
        hint.setWordWrap(True)
        box.addWidget(hint)
        layout.addWidget(group)

        self.buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel, self)
        self.buttons.button(QDialogButtonBox.Save).setDefault(True)
        self.buttons.accepted.connect(self.accept)
        self.buttons.rejected.connect(self.reject)
        layout.addWidget(self.buttons)
        for signal in (self.start_edit.timeChanged, self.end_edit.timeChanged, self.folder_edit.textChanged,
                       self.url_edit.textChanged):
            signal.connect(self._validate)

    def _browse(self):
        folder = QFileDialog.getExistingDirectory(self, tr('保存位置'), self.folder_edit.text())
        if folder:
            self.folder_edit.setText(os.path.normpath(folder))

    def _validate(self):
        folder = self.folder_edit.text().strip()
        self.buttons.button(QDialogButtonBox.Save).setEnabled(
            self.start_edit.time() < self.end_edit.time() and (not folder or os.path.isabs(folder))
            and (not self.url_edit.text().strip() or bool(self.attendance_url())))

    def attendance_url(self):
        return worktime.normalize_url(self.url_edit.text())

    def rules(self):
        return worktime.normalize_rules({
            'work_minutes': round(self.work_spin.value() * 60), 'lunch_minutes': self.lunch_spin.value(),
            'core_start': self.start_edit.time().toString('HH:mm'), 'core_end': self.end_edit.time().toString('HH:mm'),
            'notify': self.notify_check.isChecked(), 'check': self.check_check.isChecked(),
            'lunch_start': self.lunch_edit.time().toString('HH:mm'),
        })

    def effective_date(self):
        return self.from_edit.date().toPyDate()

    def export(self):
        folder = self.folder_edit.text().strip()
        folder = os.path.normpath(folder) if folder else ''
        if os.path.normcase(folder) == os.path.normcase(os.path.normpath(self._default_folder)):
            folder = ''  # 沿用默认位置，程序移动后仍然有效
        return {'html': self.html_check.isChecked(), 'txt': self.txt_check.isChecked(), 'folder': folder}


class WorkCalendar(QCalendarWidget):
    """每格显示当天工时，颜色表示状态；底色区分周末和节假日，角标“休 / 班”表示放假和调休上班。"""

    def __init__(self, parent):
        super().__init__(parent)
        self.rows = {}
        self.data = worktime.WorkTimeData()
        self.now = worktime.beijing_now()
        self.setNavigationBarVisible(False)
        self.setVerticalHeaderFormat(QCalendarWidget.NoVerticalHeader)
        self.setHorizontalHeaderFormat(QCalendarWidget.ShortDayNames)
        self.setLocale(QLocale(QLocale.English if i18n._app_language == 'en' else QLocale.Chinese))
        self.setFirstDayOfWeek(Qt.Monday)  # setLocale 会重置每周首日，必须放在其后

    def show_rows(self, rows, now, data):
        self.rows = {row.day: row for row in rows}
        self.data = data
        self.now = now
        for weekday in range(1, 8):
            text = QTextCharFormat()
            text.setForeground(_theme.qcolor('fg-muted'))
            text.setBackground(_theme.qcolor('surface-card'))
            self.setWeekdayTextFormat(Qt.DayOfWeek(weekday), text)
        self.updateCells()

    def paintCell(self, painter, rect, value):
        day = value.toPyDate()
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.fillRect(rect, _theme.qcolor('editor-bg'))
        area = QRectF(rect).adjusted(2.5, 2.5, -2.5, -2.5)
        in_month = (day.year, day.month) == (self.yearShown(), self.monthShown())
        row = self.rows.get(day) if in_month else None
        today = day == worktime.work_date(self.now)
        kind, holiday = self.data.day_type(day), self.data.holidays.get(day)
        if not in_month:
            painter.setOpacity(0.4)
        if kind in (worktime.WEEKEND, worktime.HOLIDAY):
            tint = QColor(_status_color(kind))
            tint.setAlpha(34)
            painter.setPen(Qt.NoPen)
            painter.setBrush(tint)
            painter.drawRoundedRect(area, 6, 6)
        if in_month and value == self.selectedDate():
            painter.setPen(QPen(_theme.qcolor('focus-border'), 1.6))
            painter.setBrush(_theme.qcolor('list-hover-bg'))
            painter.drawRoundedRect(area, 6, 6)
        base = painter.font()
        if row and row.record and row.record.core_gaps(self.now):
            badge = QFont(base)
            badge.setBold(True)
            painter.setFont(badge)
            painter.setPen(QColor(_status_color(worktime.CORE)))
            painter.drawText(area.adjusted(4, 1, 0, 0), Qt.AlignLeft | Qt.AlignTop, tr('核'))
        if kind == worktime.HOLIDAY or (kind == worktime.WORK and day.weekday() >= 5):
            badge = QFont(base)
            badge.setBold(True)
            badge.setPointSizeF(base.pointSizeF() * 0.78)
            painter.setFont(badge)
            painter.setPen(QColor(_status_color(worktime.HOLIDAY if kind == worktime.HOLIDAY else worktime.ACTIVE)))
            painter.drawText(area.adjusted(0, 2, -5, 0), Qt.AlignRight | Qt.AlignTop,
                             tr('休') if kind == worktime.HOLIDAY else tr('班'))
        font = QFont(base)
        font.setBold(today)
        painter.setFont(font)
        if today:
            painter.setPen(_theme.qcolor('link-fg'))
        else:
            painter.setPen(QColor(_status_color(kind)) if kind in (worktime.WEEKEND, worktime.HOLIDAY)
                           else _theme.qcolor('fg'))
        half = area.height() / 2
        painter.drawText(area.adjusted(0, 1, 0, -half), Qt.AlignCenter, str(day.day))
        if row is None and (kind in (worktime.HOLIDAY, worktime.OFF) or self.data.full_day(day)):
            font.setBold(False)
            font.setPointSizeF(font.pointSizeF() * 0.9)
            painter.setFont(font)
            painter.setPen(QColor(_status_color(worktime.OFF if kind == worktime.WORK else kind)))
            painter.drawText(area.adjusted(0, half - 1, 0, -1), Qt.AlignCenter,
                             tr(holiday.name) if kind == worktime.HOLIDAY else
                             tr('假') if kind == worktime.WORK else status_labels()[kind])
        elif row is not None:
            record, status = row.record, row.status
            font.setBold(False)
            font.setPointSizeF(font.pointSizeF() * 0.9)
            painter.setFont(font)
            painter.setPen(QColor(_status_color(status)))
            if record is None and status == worktime.HOLIDAY:
                text = tr(holiday.name)
            elif record is None or status == worktime.OFF:
                text = tr('假') if row.taken else status_labels()[status]
            elif record.ongoing(self.now) or record.last <= record.first:
                text = record.first.strftime('%H:%M')
            else:
                text = tr('{} 小时').format(f'{record.worked_minutes / 60:.1f}')
            painter.drawText(area.adjusted(0, half - 1, 0, -1), Qt.AlignCenter, text)
        painter.restore()


class WorkTimeDialog(QDialog):
    changed = pyqtSignal()

    def __init__(self, parent, store=None, clock=worktime.beijing_now):
        super().__init__(parent)
        self.store = store or worktime.WorkTimeStore()
        self._clock = clock
        self._signature = None
        self._history_minute = None
        self._attendance = None
        self.data = worktime.WorkTimeData()
        today = worktime.work_date(clock())
        self._today = today
        self._month = today.year, today.month
        self.setWindowTitle(tr('工时记录'))
        self.setWindowFlags(self.windowFlags() | Qt.WindowMinimizeButtonHint)
        self.resize(780, 660)
        _theme.bind_style(self, _CSS)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 16, 18, 14)
        layout.setSpacing(12)
        self._build_welcome(layout)
        self._build_today(layout)
        self._build_history(layout)
        self._build_footer(layout)
        self._select_day(today)
        self.timer = QTimer(self)
        self.timer.timeout.connect(self.refresh)
        self.refresh(force=True)

    # ---------- 布局 ----------
    def _button(self, text, callback, name=''):
        button = QPushButton(text, self)
        button.setAutoDefault(False)
        if name:
            button.setObjectName(name)
        button.clicked.connect(lambda _checked=False: callback())
        return button

    def _build_welcome(self, layout):
        self.welcome = QFrame(self)
        self.welcome.setObjectName('tabexCard')
        row = QHBoxLayout(self.welcome)
        row.setContentsMargins(16, 12, 16, 12)
        row.setSpacing(16)
        text = QLabel(tr('开启后，每天 03:00 后第一次登录或解锁电脑会记为上班时间，重启不会重置。\n'
                         '记录程序随 Windows 启动，数据只保存在本机。'), self.welcome)
        text.setWordWrap(True)
        row.addWidget(text, 1)
        self.start_button = self._button(tr('开始记录'), lambda: self.set_enabled(True), 'tabexPrimaryBtn')
        row.addWidget(self.start_button)
        layout.addWidget(self.welcome)

    def _build_today(self, layout):
        card = QFrame(self)
        card.setObjectName('tabexCard')
        box = QVBoxLayout(card)
        box.setContentsMargins(18, 14, 18, 14)
        box.setSpacing(10)
        header = QHBoxLayout()
        self.today_label = QLabel(card)
        self.today_label.setObjectName('worktimeTitle')
        self.today_status = QLabel(card)
        header.addWidget(self.today_label)
        header.addStretch(1)
        header.addWidget(self.today_status)
        self.leave_button = self._button(tr('登记请假'), lambda: self.edit_leave(self._today))
        self.finish_button = self._button(tr('今天结束记录'), self.toggle_finish)
        header.addWidget(self.leave_button)
        header.addWidget(self.finish_button)
        box.addLayout(header)
        metrics = QHBoxLayout()
        metrics.setSpacing(16)
        self.metrics = {}
        for key, caption in (('first', tr('上班时间')), ('leave', tr('可下班时间')), ('remaining', tr('还需'))):
            column = QVBoxLayout()
            column.setSpacing(2)
            title = QLabel(caption, card)
            title.setObjectName('tabexMutedLabel')
            value = QLabel('—', card)
            value.setObjectName('worktimeAccent' if key == 'leave' else 'worktimeValue')
            column.addWidget(title)
            column.addWidget(value)
            metrics.addLayout(column, 1)
            self.metrics[key] = value
        box.addLayout(metrics)
        self.progress = QProgressBar(card)
        self.progress.setObjectName('worktimeProgress')
        self.progress.setTextVisible(False)
        self.progress.setRange(0, 1000)
        box.addWidget(self.progress)
        self.rule_label = QLabel(card)
        self.rule_label.setObjectName('tabexMutedLabel')
        self.rule_label.setWordWrap(True)
        box.addWidget(self.rule_label)
        layout.addWidget(card)

    def _build_history(self, layout):
        header = QHBoxLayout()
        header.setSpacing(6)
        self.today_button = self._button(tr('今日'), self.go_today)
        self.today_button.setToolTip(tr('回到今天'))
        self.previous_button = self._button('‹', lambda: self.move_month(-1))
        self.previous_button.setToolTip(tr('上个月'))
        self.next_button = self._button('›', lambda: self.move_month(1))
        self.next_button.setToolTip(tr('下个月'))
        for button in (self.previous_button, self.next_button):
            button.setAccessibleName(button.toolTip())
            button.setFixedWidth(40)
        self.month_label = QLabel(self)
        self.month_label.setObjectName('worktimeTitle')
        self.month_label.setAlignment(Qt.AlignCenter)
        self.month_label.setMinimumWidth(90)
        self.summary_label = QLabel(self)
        self.summary_label.setObjectName('tabexMutedLabel')
        header.addWidget(self.today_button)
        header.addWidget(self.previous_button)
        header.addWidget(self.month_label)
        header.addWidget(self.next_button)
        header.addSpacing(8)
        header.addWidget(self.summary_label)
        header.addStretch(1)
        self.views = QStackedWidget(self)
        group = QButtonGroup(self)
        self.view_buttons = []
        for index, text in enumerate((tr('日历'), tr('列表'))):
            button = self._button(text, lambda index=index: self.show_view(index), 'worktimeView')
            button.setCheckable(True)
            button.setChecked(index == 0)
            group.addButton(button, index)
            header.addWidget(button)
            self.view_buttons.append(button)
        layout.addLayout(header)
        self.views.addWidget(self._build_calendar())
        self.views.addWidget(self._build_table())
        layout.addWidget(self.views, 1)

    def _build_calendar(self):
        page = QWidget(self)
        row = QHBoxLayout(page)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(12)
        self.calendar = WorkCalendar(page)
        self.calendar.selectionChanged.connect(self._fill_detail)
        self.calendar.currentPageChanged.connect(self._calendar_page_changed)
        self.calendar.activated.connect(lambda value: self.edit_day(value.toPyDate()))
        column = QVBoxLayout()
        column.setSpacing(6)
        column.addWidget(self.calendar, 1)
        self.legend = QLabel(page)
        self.legend.setWordWrap(True)
        self.legend.setTextFormat(Qt.RichText)
        self.legend.setObjectName('tabexMutedLabel')
        column.addWidget(self.legend)
        row.addLayout(column, 1)
        card = QFrame(page)
        card.setObjectName('tabexCard')
        card.setFixedWidth(230)
        box = QVBoxLayout(card)
        box.setContentsMargins(16, 14, 16, 14)
        box.setSpacing(10)
        self.detail_title = QLabel(card)
        self.detail_title.setObjectName('worktimeTitle')
        self.detail_type = QLabel(card)
        heading = QVBoxLayout()
        heading.setSpacing(2)
        heading.addWidget(self.detail_title)
        heading.addWidget(self.detail_type)
        box.addLayout(heading)
        form = QFormLayout()
        form.setHorizontalSpacing(14)
        form.setVerticalSpacing(8)
        self.details = []
        for caption in headers()[1:]:
            title = QLabel(caption, card)
            title.setObjectName('tabexMutedLabel')
            value = QLabel(card)
            value.setWordWrap(True)
            value.setTextFormat(Qt.PlainText)
            value.setTextInteractionFlags(Qt.TextSelectableByMouse)
            form.addRow(title, value)
            self.details.append((title, value))
        box.addLayout(form)
        self.detail_empty = QLabel(tr('当天没有记录'), card)
        self.detail_empty.setObjectName('tabexMutedLabel')
        box.addWidget(self.detail_empty)
        box.addStretch(1)
        self.detail_button = self._button('', lambda: self.edit_day(self._selected_day()))
        self.off_button = self._button('', lambda: self.edit_leave(self._selected_day()))
        actions = QHBoxLayout()
        actions.setSpacing(8)
        actions.addWidget(self.detail_button, 1)
        actions.addWidget(self.off_button, 1)
        box.addLayout(actions)
        row.addWidget(card)
        return page

    def _build_table(self):
        self.table = QTreeWidget(self)
        self.table.setHeaderLabels(headers())
        self.table.setRootIsDecorated(False)
        self.table.setUniformRowHeights(True)
        self.table.setAlternatingRowColors(True)
        view = self.table.header()
        view.setStretchLastSection(True)
        view.setSectionResizeMode(QHeaderView.ResizeToContents)
        view.setSectionResizeMode(len(headers()) - 1, QHeaderView.Stretch)
        self.table.itemActivated.connect(lambda *_args: self.edit_selected())
        self.table.itemSelectionChanged.connect(self._update_buttons)
        self.table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self._show_menu)
        self.empty_label = QLabel(tr('这个月没有记录'), self.table.viewport())
        self.empty_label.setObjectName('tabexMutedLabel')
        self.empty_label.setAlignment(Qt.AlignCenter)
        empty = QVBoxLayout(self.table.viewport())
        empty.addWidget(self.empty_label)
        return self.table

    def _build_footer(self, layout):
        footer = QHBoxLayout()
        footer.setSpacing(8)
        self.enabled_check = QCheckBox(tr('开机自动记录'), self)
        self.enabled_check.clicked.connect(self.set_enabled)
        footer.addWidget(self.enabled_check)
        footer.addStretch(1)
        self.add_button = self._button(tr('补记...'), lambda: self.edit_day(None))
        self.edit_button = self._button(tr('修改...'), self.edit_selected)
        self.more_button = QPushButton(tr('更多'), self)
        self.more_button.setObjectName('worktimeMore')
        self.more_button.setAutoDefault(False)
        menu = QMenu(self.more_button)
        _theme.apply_menu_style(menu)
        menu.addAction(tr('打开保存位置'), self.open_folder)
        self.export_action = menu.addAction(tr('导出 CSV...'), self.export)
        menu.addSeparator()
        menu.addAction(tr('设置...'), self.edit_settings)
        self.more_button.setMenu(menu)
        self.check_button = self._button(tr('考勤检查'), self.show_attendance)
        self.month_button = self._button(tr('月报'), self.open_month_report, 'tabexPrimaryBtn')
        self.month_button.setToolTip(tr('在浏览器中打开所选月份的图表和明细'))
        for button in (self.add_button, self.edit_button, self.more_button, self.check_button, self.month_button):
            footer.addWidget(button)
        layout.addLayout(footer)

    # ---------- 刷新 ----------
    def present(self):
        self.refresh(force=True)
        if self.isMinimized():
            self.showNormal()
        self.show()
        _theme.apply_window_frame(self)
        self.raise_()
        self.activateWindow()

    def showEvent(self, event):
        super().showEvent(event)
        self.timer.start(5000)

    def hideEvent(self, event):
        self.timer.stop()
        super().hideEvent(event)

    def refresh(self, force=False):
        """时间每次都更新；历史只在数据或日期变化时重建，避免打断选择。"""
        now = self._clock()
        signature = self.store.signature()
        today = worktime.work_date(now)
        if force or signature != self._signature or today != self._today:
            try:
                self.data = self.store.load()
                self._signature = signature
            except OSError as error:
                debug_print(f'[WorkTime] cannot read records: {error}')
                self.rule_label.setText(tr('无法读取工时记录：{}').format(error))
                return
            new_day, self._today = today != self._today, today
            if new_day:
                self._month = today.year, today.month
                self._select_day(today)
            self._fill_history(now)
        elif now.replace(second=0, microsecond=0) != self._history_minute:
            self._fill_history(now)
        self._fill_today(now)

    def _fill_today(self, now):
        data = self.data
        self.welcome.setVisible(not data.enabled)
        self.enabled_check.setChecked(data.enabled)
        self.enabled_check.setVisible(data.enabled)
        self.today_label.setText(tr('今天 {}').format(f'{self._today:%m-%d} {weekday_text(self._today)}'))
        rules = data.rules_for(self._today)
        rule = rule_text(rules)
        record = data.record(self._today)
        self.leave_button.setVisible(data.day_type(self._today) == worktime.WORK)
        self.leave_button.setText(tr('修改请假') if data.leave(self._today) else tr('登记请假'))
        self.finish_button.setVisible(bool(record and data.enabled))
        self.finish_button.setText(tr('恢复今日记录') if record and record.fixed_end else tr('今天结束记录'))
        self.finish_button.setToolTip(tr('恢复后按首末时间连续计算，包括中间间隔。') if record and record.fixed_end
                                      else tr('固定离开时间，今天后续使用电脑不再增加工时。'))
        if record is None:
            for value in self.metrics.values():
                value.setText('—')
            self.progress.setValue(0)
            self.today_status.setText(day_type_text(data, self._today) if data.day_status(self._today, now) == worktime.OFF else '')
            self.today_status.setStyleSheet('')
            self.rule_label.setText(worktime_report.taken_text(data, self._today, data.leave(self._today))
                                    if data.leave(self._today) else rule)
            return
        status = record.status(now)
        self.today_status.setText((tr('今日已结束') + ' · ' if record.fixed_end else '') + status_labels()[status])
        self.today_status.setStyleSheet(f'color: {_status_color(status)}; font-weight: 600;')
        self.metrics['first'].setText(clock_text(record.first, record.day))
        if not record.workday:
            self.metrics['leave'].setText('—')
            self.metrics['remaining'].setText('—')
            self.progress.setValue(0)
            self.rule_label.setText(day_type_text(data, record.day) + ' · ' +
                                    tr('今日工时 {}').format(duration_text(record.minutes_at(now, rules))))
            return
        minutes = remaining_minutes(record, now)
        self.metrics['leave'].setText(clock_text(record.leave_at, record.day))
        if record.fixed_end:
            remaining = tr('仅提醒：差 {}').format(duration_text(record.missing_minutes)) if (
                0 < record.missing_minutes < worktime.LEAVE_PROMPT_MINUTES) else status_labels()[status]
        elif minutes:
            remaining = duration_text(minutes)
        else:
            remaining = tr('可以下班了') if status == worktime.DONE else tr('工时已满')
        self.metrics['remaining'].setText(remaining)
        worked = record.minutes_at(now, rules)
        self.progress.setValue(min(1000, 1000 * worked // max(1, record.required_minutes - record.taken_minutes)))
        rule = tr('今日工时 {}').format(duration_text(worked)) + ' · ' + worktime_report.attendance_text(record, now, rules)
        self.progress.setToolTip(rule_text(rules))
        if record.taken_minutes:
            rule = worktime_report.taken_text(data, record.day, record.taken_minutes) + tr('。') + ' ' + rule
        self.rule_label.setText(rule)

    def _rows(self, now):
        return month_rows(self.data, *self._month, now)

    def _fill_history(self, now):
        self._history_minute = now.replace(second=0, microsecond=0)
        rows = self._rows(now)
        self._fill_table(rows)
        self.calendar.setMaximumDate(self._last_date())
        self.calendar.show_rows(rows, now, self.data)
        year, month = self._month
        self._fill_legend(year)
        self.month_label.setText(f'{year}-{month:02d}')
        self.next_button.setEnabled(self._month < (self._last_date().year(), 12))
        self.month_button.setEnabled(self._month <= (self._today.year, self._today.month))
        self.summary_label.setText(tr('记录 {} 天').format(sum(row.record is not None for row in rows)))
        pending = len(self.data.pending_issues(now))
        self.check_button.setText(tr('考勤检查 ({})').format(pending) if pending else tr('考勤检查'))
        self._fill_detail()

    def _last_date(self):
        """日历可翻到已公布放假安排的最后一年，便于提前查看假期和标记休假。"""
        return QDate(max(self._today.year, self.data.holidays.last_year), 12, 31)

    def _fill_legend(self, year):
        def item(mark, status, text):
            return f'<span style="color: {_status_color(status)}">{mark}</span>&nbsp;{text}'
        parts = [item('■', worktime.WEEKEND, tr('周末')), item('■', worktime.HOLIDAY, tr('节假日')),
                 item(f"<b>{tr('班')}</b>", worktime.ACTIVE, tr('调休上班')),
                 item(f"<b>{tr('核')}</b>", worktime.CORE, tr('核心时间不足')),
                 item(tr('假'), worktime.OFF, tr('全天请假'))]
        if year not in self.data.holidays.years:
            parts.append(tr('没有 {} 年的放假安排').format(year))
        self.legend.setText('&nbsp;&nbsp;&nbsp;&nbsp;'.join(parts))

    def _fill_table(self, rows):
        item = self.table.currentItem()
        selected = item.data(0, Qt.UserRole) if item is not None and item.isSelected() else None
        self.table.clear()
        for row in rows:
            item = QTreeWidgetItem([f'{row.day:%m-%d}  {weekday_text(row.day)}', *row.cells])
            item.setData(0, Qt.UserRole, row.day.isoformat())
            item.setForeground(STATUS_COLUMN, QBrush(QColor(_status_color(row.status))))
            item.setToolTip(len(row.cells), row.cells[-1])
            self.table.addTopLevelItem(item)
            if item.data(0, Qt.UserRole) == selected:
                self.table.setCurrentItem(item)
        self.empty_label.setVisible(not rows)

    def _fill_detail(self):
        day, now = self.calendar.selectedDate().toPyDate(), self._clock()
        row = next((item for item in month_rows(self.data, day.year, day.month, now) if item.day == day), None)
        self.detail_title.setText(f'{day:%m-%d} {weekday_text(day)}')
        kind = self.data.day_type(day)
        self.detail_type.setText(day_type_text(self.data, day))
        self.detail_type.setStyleSheet(f"color: {_status_color(kind) if kind != worktime.WORK else _theme.color('fg-muted')};")
        cells = row.cells if row is not None else ('',) * len(self.details)
        for (title, value), text in zip(self.details, cells):
            shown = bool(text) and (row.record is not None or text != '—')
            value.setText(text)
            title.setVisible(shown)
            value.setVisible(shown)
        if row is not None:
            self.details[STATUS_COLUMN - 1][1].setStyleSheet(
                f'color: {_status_color(row.status)}; font-weight: 600;')
        if row is None:
            self.detail_empty.setText(worktime_report.taken_text(self.data, day, self.data.leave(day))
                                      if self.data.leave(day) else tr('当天没有记录'))
        self.detail_empty.setVisible(row is None)
        self.detail_button.setEnabled(day <= self._today)
        self.today_button.setEnabled(day != self._today)
        self.detail_button.setText(tr('修改...') if row is not None and row.record is not None else tr('补记...'))
        self.off_button.setText(tr('修改请假') if self.data.leave(day) else tr('登记请假'))
        self.off_button.setVisible(kind == worktime.WORK)
        self._update_buttons()

    def edit_leave(self, day):
        minutes = self.data.leave(day)
        record = self.data.record(day)
        if not minutes:
            if record is None:
                minutes = self.data.rules_for(day)['work_minutes']
            elif not record.ongoing(self._clock()):
                minutes = record.leave_minutes
        result = request_leave(self, self.data, self._clock(), [day], minutes)
        if result is not None:
            self._apply(lambda: self.store.update(lambda data: data.set_leave(day, *result)))

    def toggle_finish(self):
        now = self._clock()
        day = worktime.work_date(now)
        if day != self._today:
            self.refresh(force=True)
            return
        record = self.data.record(day)
        if record is None:
            return
        if record.fixed_end:
            self._apply(lambda: self.store.update(lambda data: data.mark([day], manual_last=None, handled=False)))
        else:
            self._apply(lambda: self.store.update(lambda data: data.finish_today(now)))

    def show_view(self, index):
        self.views.setCurrentIndex(index)
        self.view_buttons[index].setChecked(True)
        self._update_buttons()

    def _select_day(self, day):
        """在日历中选中某天并翻到所在月份，不触发翻页回调。"""
        blocked = self.calendar.blockSignals(True)
        self.calendar.setMaximumDate(self._last_date())
        self.calendar.setSelectedDate(QDate(day.year, day.month, day.day))
        self.calendar.setCurrentPage(day.year, day.month)
        self.calendar.blockSignals(blocked)

    def _show_month(self, year, month):
        """切换月份：本月选中今天，其他月份选中最近一条记录或 1 日。"""
        self._month = year, month
        if self._month == (self._today.year, self._today.month):
            day = self._today
        else:
            rows = self._rows(self._clock())
            day = rows[0].day if rows else date(year, month, 1)
        self._select_day(day)
        self._fill_history(self._clock())

    def go_today(self):
        self._show_month(self._today.year, self._today.month)

    def move_month(self, step):
        year, month = self._month
        index = year * 12 + month - 1 + step
        self._show_month(index // 12, index % 12 + 1)

    def _calendar_page_changed(self, year, month):
        """滚轮翻页或点到相邻月份的日期。"""
        if (year, month) == self._month:
            return
        selected = self.calendar.selectedDate()
        if (selected.year(), selected.month()) == (year, month):
            self._month = year, month
            self._fill_history(self._clock())
        else:
            self._show_month(year, month)

    def _selected_day(self):
        if self.views.currentIndex() == 0:
            return self.calendar.selectedDate().toPyDate()
        item = self.table.currentItem()
        return date.fromisoformat(item.data(0, Qt.UserRole)) if item is not None and item.isSelected() else None

    def _update_buttons(self):
        listing = self.views.currentIndex() == 1
        self.add_button.setVisible(listing)
        self.edit_button.setVisible(listing)
        self.edit_button.setEnabled(listing and self._selected_day() is not None)
        self.export_action.setEnabled(self.table.topLevelItemCount() > 0)

    # ---------- 操作 ----------
    def _apply(self, action):
        """执行会写入数据的操作并刷新；失败时说明原因。"""
        try:
            action()
            succeeded = True
        except Exception as error:  # COM 快捷方式错误不是 OSError
            debug_print(f'[WorkTime] action failed: {error}')
            QMessageBox.warning(self, tr('工时记录'), tr('操作失败：{}').format(error))
            succeeded = False
        if succeeded:
            self._save_reports()
        self.refresh(force=True)
        self.changed.emit()
        return succeeded

    def _save_reports(self):
        try:
            worktime_report.save_reports(self.store, self._clock())
            return True
        except OSError as error:
            debug_print(f'[WorkTime] report failed: {error}')
            QMessageBox.warning(self, tr('工时记录'), tr('记录已保存，但无法写入 HTML / TXT 文件：{}').format(error))
            return False

    def set_enabled(self, enabled):
        return self._apply(lambda: worktime.set_enabled(self.store, bool(enabled)))

    def edit_selected(self):
        day = self._selected_day()
        if day is not None:
            self.edit_day(day)

    def edit_day(self, day):
        if day is not None and day > self._today:
            return  # 还没到的日期只能标记休假
        if day is not None and self.data.full_day(day):
            self.edit_leave(day)
            return
        dialog = DayEditor(self, self.data, self._clock(), day)
        try:
            if dialog.exec_() == QDialog.Accepted:
                target, first, last, note, kind, leave, leave_type = dialog.values
                self._month = target.year, target.month
                self._select_day(target)
                self._apply(lambda: self.store.update(
                    lambda data: data.edit(target, first, last, note, kind, leave, leave_type)))
        finally:
            dialog.deleteLater()

    def delete_day(self, day):
        if QMessageBox.question(self, tr('删除记录'), tr('删除 {} 的工时记录？此操作无法撤销。').format(day.isoformat()),
                                QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        self._apply(lambda: self.store.update(lambda data: data.raw['days'].pop(day.isoformat(), None)))

    def _show_menu(self, position):
        day = self._selected_day()
        if day is None or self.table.itemAt(position) is None:
            return
        menu = QMenu(self)
        _theme.apply_menu_style(menu)
        menu.addAction(tr('修改...'), lambda: self.edit_day(day))
        delete = menu.addAction(tr('删除记录'), lambda: self.delete_day(day))
        delete.setEnabled(day != self._today)  # 今天仍在记录，删除后会立即重新生成
        menu.exec_(self.table.viewport().mapToGlobal(position))
        menu.deleteLater()

    def edit_settings(self):
        dialog = WorkTimeSettingsDialog(self, self.data, worktime_report.default_folder(self.store), self._today)
        try:
            if dialog.exec_() == QDialog.Accepted:
                rules, export, url = dialog.rules(), dialog.export(), dialog.attendance_url()
                start = dialog.effective_date()
                self._apply(lambda: self.store.update(lambda data: (
                    data.set_rules(rules, start), data.raw.update(export=export, attendance_url=url))))
        finally:
            dialog.deleteLater()

    def open_month_report(self):
        open_month_report(self, self.store, self._month, self._clock())

    def show_attendance(self):
        from .worktime_attendance import AttendanceDialog
        if self._attendance is None:
            self._attendance = AttendanceDialog(self, self.store, self._clock)
            self._attendance.changed.connect(lambda: self._apply(lambda: None))
        self._attendance.present()

    def open_folder(self):
        if not self._save_reports():
            return
        folder = worktime_report.report_folder(self.store, self.data)
        if not os.path.isdir(folder):
            QMessageBox.information(self, tr('工时记录'), tr('尚未开启自动保存，请先在“设置”中选择 HTML 或 TXT。'))
            return
        QDesktopServices.openUrl(QUrl.fromLocalFile(folder))

    def export(self):
        name = f"{tr('工时记录')}-{self._month[0]}-{self._month[1]:02d}.csv"
        path, _filter = QFileDialog.getSaveFileName(
            self, tr('导出 CSV...'), os.path.join(os.path.expanduser('~'), 'Documents', name), 'CSV (*.csv)')
        if not path:
            return
        columns = headers()
        columns[4] = tr('工时（小时）')
        try:
            now = self._clock()
            worktime.export_csv(path, worktime_report.csv_rows(self._rows(now), now), columns)
        except OSError as error:
            QMessageBox.warning(self, tr('工时记录'), tr('导出失败：{}').format(error))


class LeaveReminder(QWidget):
    """屏幕右下角的置顶提醒：保持到用户关闭；不抢输入焦点，避免正在打字时被误关。"""

    opened = pyqtSignal()
    closed = pyqtSignal()

    def __init__(self, record, rules):
        super().__init__(None, Qt.Tool | Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint)
        self.day = record.day
        self.setAttribute(Qt.WA_ShowWithoutActivating, True)
        self.setAttribute(Qt.WA_TranslucentBackground, True)
        self.setWindowTitle(tr('可以下班了'))
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        card = QFrame(self)
        card.setObjectName('worktimeReminder')
        _theme.bind_style(card, _CSS + """
QFrame#worktimeReminder { background: @editor-bg; border: 1px solid @chrome-border; border-left: 4px solid @button-bg;
    border-radius: 12px; }
QLabel#worktimeReminderTitle { color: @fg; font-size: 15pt; font-weight: 600; }
""")
        outer.addWidget(card)
        box = QVBoxLayout(card)
        box.setContentsMargins(20, 16, 20, 16)
        box.setSpacing(8)
        title = QLabel(tr('可以下班了'), card)
        title.setObjectName('worktimeReminderTitle')
        box.addWidget(title)
        hours = (rules['work_minutes'] - record.taken_minutes) / 60
        self.message = QLabel(tr('今天 {} 上班，已满 {} 小时工时，辛苦了！').format(
            clock_text(record.first, record.day), f'{hours:g}'), card)
        box.addWidget(self.message)
        box.addSpacing(6)
        row = QHBoxLayout()
        row.addStretch(1)
        self.open_button = QPushButton(tr('查看记录'), card)
        self.open_button.clicked.connect(self._open)
        self.close_button = QPushButton(tr('知道了'), card)
        self.close_button.setObjectName('tabexPrimaryBtn')
        self.close_button.clicked.connect(self.close)
        row.addWidget(self.open_button)
        row.addWidget(self.close_button)
        box.addLayout(row)
        self.setMinimumWidth(360)

    def _open(self):
        self.opened.emit()
        self.close()

    def closeEvent(self, event):
        super().closeEvent(event)
        self.closed.emit()

    def present(self):
        self.adjustSize()
        area = QApplication.primaryScreen().availableGeometry()
        self.move(area.right() - self.width() - 16, area.bottom() - self.height() - 16)
        self.show()
        self.raise_()
