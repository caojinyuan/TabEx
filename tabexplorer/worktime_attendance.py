"""考勤检查：列出工时不足、迟到早退和全天没有记录的日期，给出请假时长，并跳转到考勤系统。"""

from PyQt5.QtCore import Qt, QUrl, pyqtSignal
from PyQt5.QtGui import QDesktopServices
from PyQt5.QtWidgets import (
    QApplication, QDialog, QFrame, QHBoxLayout, QInputDialog, QLabel, QLineEdit, QMessageBox, QPushButton,
    QScrollArea, QVBoxLayout, QWidget,
)

from . import theme as _theme
from . import worktime
from .debuglog import debug_print
from .i18n import tr
from .worktime_dialog import _CSS, request_leave
from .worktime_report import duration_text, issue_reasons, leave_text, weekday_text


class AttendanceDialog(QDialog):
    """quiet 用于上班时自动弹出：置顶但不抢输入焦点。"""

    changed = pyqtSignal()

    def __init__(self, parent, store, clock=worktime.beijing_now, quiet=False):
        super().__init__(parent)
        self.store, self._clock, self.quiet = store, clock, quiet
        self.day = worktime.work_date(clock())
        self.groups = []
        self.setWindowTitle(tr('考勤检查'))
        if quiet:
            self.setWindowFlags(self.windowFlags() | Qt.WindowStaysOnTopHint)
            self.setAttribute(Qt.WA_ShowWithoutActivating, True)
        self.resize(580, 420)
        _theme.bind_style(self, _CSS)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 16, 18, 14)
        layout.setSpacing(10)
        self.title = QLabel(self)
        self.title.setObjectName('worktimeTitle')
        layout.addWidget(self.title)
        self.hint = QLabel(self)
        self.hint.setObjectName('tabexMutedLabel')
        self.hint.setWordWrap(True)
        layout.addWidget(self.hint)
        self.scroll = QScrollArea(self)
        self.scroll.setWidgetResizable(True)
        self.scroll.setFrameShape(QFrame.NoFrame)
        layout.addWidget(self.scroll, 1)
        footer = QHBoxLayout()
        footer.setSpacing(8)
        self.all_button = self._button(tr('全部已处理'), lambda: self._mark(
            [issue.day for group in self.groups for issue in group], handled=True))
        self.close_button = self._button(tr('下个工作日再提醒') if quiet else tr('关闭'), self.close)
        self.site_button = self._button(tr('去考勤系统填写'), self.open_site, 'tabexPrimaryBtn')
        footer.addWidget(self.all_button)
        footer.addStretch(1)
        footer.addWidget(self.close_button)
        footer.addWidget(self.site_button)
        layout.addLayout(footer)
        self.reload()

    def _button(self, text, callback, name=''):
        button = QPushButton(text, self)
        button.setAutoDefault(False)
        if name:
            button.setObjectName(name)
        button.clicked.connect(lambda _checked=False: callback())
        return button

    def reload(self):
        try:
            data = self.store.load()
        except OSError as error:
            self.title.setText(tr('无法读取工时记录：{}').format(error))
            return
        issues = data.pending_issues(self._clock())
        self.data = data
        self.groups = data.group_issues(issues)
        content = QWidget()
        box = QVBoxLayout(content)
        box.setContentsMargins(0, 0, 4, 0)
        box.setSpacing(8)
        for group in self.groups:
            box.addWidget(self._card(group, data.rules_for(group[0].day)))
        box.addStretch(1)
        previous = self.scroll.takeWidget()
        if previous is not None:
            previous.deleteLater()  # 可能正处于其中按钮的点击回调里，不能立即销毁
        self.scroll.setWidget(content)
        self.all_button.setVisible(bool(issues))
        if issues:
            self.title.setText(tr('有 {} 天考勤需要处理').format(len(issues)))
            self.hint.setText(tr('缺口不足 5 分钟仅提醒。其他缺口按整小时向上取整。登记仅保存在本机，不代替公司审批。'))
        else:
            self.title.setText(tr('考勤正常'))
            self.hint.setText(tr('上月至今没有需要处理的日期。'))

    def _card(self, group, rules):
        card = QFrame()
        card.setObjectName('tabexCard')
        row = QHBoxLayout(card)
        row.setContentsMargins(14, 10, 12, 10)
        row.setSpacing(10)
        column = QVBoxLayout()
        column.setSpacing(3)
        first, last = group[0], group[-1]
        heading = f'{first.day:%m-%d} {weekday_text(first.day)}'
        if len(group) > 1:
            heading = tr('{} 至 {}，共 {} 个工作日').format(
                heading, f'{last.day:%m-%d} {weekday_text(last.day)}', len(group))
        title = QLabel(heading, card)
        title.setStyleSheet('font-weight: 600;')
        column.addWidget(title)
        for reason in issue_reasons(first, rules):
            text = QLabel(reason, card)
            text.setWordWrap(True)
            column.addWidget(text)
        absent = first.record is None
        if first.leave_minutes:
            total = duration_text(sum(issue.leave_minutes for issue in group))
            leave = QLabel(tr('需请假 {}').format(total) if absent
                           else leave_text(first), card)
            leave.setObjectName('tabexMutedLabel' if absent else '')
            if not absent:
                _theme.bind_style(leave, 'QLabel { color: #DC2626; font-weight: 600; }')
            leave.setWordWrap(True)
            column.addWidget(leave)
        row.addLayout(column, 1)
        days = [issue.day for issue in group]
        if first.leave_minutes:
            row.addWidget(self._button(tr('登记请假'), lambda: self._leave(days, first.leave_minutes)))
        row.addWidget(self._button(tr('已处理'), lambda: self._mark(days, handled=True)))
        return card

    def _leave(self, days, missing):
        result = request_leave(self, self.data, self._clock(), days, self.data.leave(days[0]) + missing)
        if result is None:
            return
        minutes, kind = result

        def apply(data):
            for day in days:
                data.set_leave(day, data.rules_for(day)['work_minutes'] if len(days) > 1 else minutes, kind)

        self._update(apply)

    def _mark(self, days, **values):
        self._update(lambda data: data.mark(days, **values))

    def _update(self, action):
        try:
            self.store.update(action)
        except OSError as error:
            debug_print(f'[WorkTime] mark failed: {error}')
            QMessageBox.warning(self, tr('考勤检查'), tr('操作失败：{}').format(error))
            return
        self.reload()
        self.changed.emit()

    def open_site(self):
        """首次使用时询问考勤系统网址并保存。"""
        try:
            url = self.store.load().attendance_url
            if not url:
                text, accepted = QInputDialog.getText(
                    self, tr('考勤系统网址'), tr('请输入公司考勤系统的网址，只需填写一次：'), QLineEdit.Normal, 'http://')
                if not accepted:
                    return
                url = worktime.normalize_url(text)
                if not url:
                    QMessageBox.warning(self, tr('考勤系统网址'), tr('网址无效，请填写以 http:// 或 https:// 开头的地址。'))
                    return
                self.store.update(lambda data: data.raw.update(attendance_url=url))
        except OSError as error:
            QMessageBox.warning(self, tr('考勤检查'), tr('操作失败：{}').format(error))
            return
        QDesktopServices.openUrl(QUrl(url))

    def present(self):
        self.reload()
        if self.quiet:
            area = QApplication.primaryScreen().availableGeometry()
            self.move(area.right() - self.width() - 16, area.bottom() - self.height() - 48)
        elif self.isMinimized():
            self.showNormal()
        self.show()
        _theme.apply_window_frame(self)
        self.raise_()
        if not self.quiet:
            self.activateWindow()
