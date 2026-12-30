"""主窗口中的工时入口：标题栏“可下班”提示与工时记录窗口。"""

import os
import threading


from PyQt5.QtCore import QTimer

from . import worktime
from .debuglog import debug_print
from .i18n import tr
from .worktime_report import clock_text, today_summary


class WorkTimeMixin:
    """由 MainWindow 继承；记录由独立的后台进程完成，这里只读取和展示。"""

    def worktime_feature_enabled(self):
        return bool(self.config.get('enable_worktime', True))

    def apply_worktime_config(self):
        """按设置显示或隐藏工时记录的入口。关闭时停止后台记录和开机启动项，历史记录和“开机自动记录”选项都保留，
        重新打开后按原来的选项恢复。"""
        enabled = self.worktime_feature_enabled()
        for widget in (getattr(self, 'worktime_button', None), getattr(self, 'worktime_action', None),
                       getattr(self, 'worktime_month_action', None)):
            if widget is not None:
                widget.setVisible(enabled)
        timer = getattr(self, '_worktime_timer', None)
        if enabled:
            if timer is None:
                self._start_worktime()
            elif not timer.isActive():
                timer.start(15000)
                self._update_worktime_button()
                if self._worktime_data is not None and self._worktime_data.enabled:
                    threading.Thread(target=self._ensure_worktime_agent, name='worktime-agent', daemon=True).start()
            return
        if timer is not None and timer.isActive():
            timer.stop()
            threading.Thread(target=self._stop_worktime_agent, name='worktime-agent', daemon=True).start()
        dialog = getattr(self, '_worktime_dialog', None)
        if dialog is not None:
            dialog.close()

    @staticmethod
    def _stop_worktime_agent():
        try:
            path = worktime.startup_shortcut_path()
            if os.path.exists(path):
                os.remove(path)
            worktime.stop_agent()
        except Exception as error:
            debug_print(f'[WorkTime] cannot stop agent: {error}')

    def _start_worktime(self):
        if not self.worktime_feature_enabled():
            self.apply_worktime_config()
            return
        self._worktime_store = worktime.WorkTimeStore()
        self._worktime_data = None
        self._worktime_signature = None
        self._worktime_timer = QTimer(self)
        self._worktime_timer.timeout.connect(self._update_worktime_button)
        self._worktime_timer.start(15000)
        self._update_worktime_button()
        if self._worktime_data is not None and self._worktime_data.enabled:
            # 查找进程、读取快捷方式可能较慢，放到后台线程；COM 需在该线程单独初始化
            threading.Thread(target=self._ensure_worktime_agent, name='worktime-agent', daemon=True).start()

    @staticmethod
    def _ensure_worktime_agent():
        try:
            import pythoncom
            pythoncom.CoInitialize()
            try:
                worktime.ensure_running()
            finally:
                pythoncom.CoUninitialize()
        except Exception as error:
            debug_print(f'[WorkTime] cannot start agent: {error}')

    def _update_worktime_button(self):
        signature = self._worktime_store.signature()
        if signature is None:
            self._worktime_data = None
        elif signature != self._worktime_signature or self._worktime_data is None:
            try:
                self._worktime_data = self._worktime_store.load()
                self._worktime_signature = signature
            except OSError as error:
                debug_print(f'[WorkTime] cannot read records: {error}')
        data, now = self._worktime_data, worktime.beijing_now()
        record = data.record(worktime.work_date(now)) if data is not None and data.enabled else None
        if record is None or not record.workday:
            self.worktime_button.setText(tr('工时记录'))
            self.worktime_button.setToolTip('\n'.join(filter(None, (
                today_summary(data, now) if record is not None else '', tr('点击打开工时记录')))))
            return
        done = record.status(now) == worktime.DONE
        self.worktime_button.setText(
            tr('可以下班了') if done else tr('可下班 {}').format(clock_text(record.leave_at, record.day)))
        self.worktime_button.setToolTip(f"{today_summary(data, now)}\n{tr('点击打开工时记录')}")

    def open_worktime_month(self):
        if not self.worktime_feature_enabled():
            return
        from .worktime_dialog import open_month_report
        now = worktime.beijing_now()
        today = worktime.work_date(now)
        open_month_report(self, worktime.WorkTimeStore(), (today.year, today.month), now)

    def show_worktime(self):
        if not self.worktime_feature_enabled():
            return
        from .worktime_dialog import WorkTimeDialog
        dialog = getattr(self, '_worktime_dialog', None)
        if dialog is None:
            dialog = self._worktime_dialog = WorkTimeDialog(self)
            dialog.changed.connect(self._update_worktime_button)
        dialog.present()
