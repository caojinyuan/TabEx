"""工时记录的后台托盘进程（`TabEx.exe --worktime-agent`），与 TabEx 主窗口是否打开无关。"""

import ctypes
import ctypes.wintypes as wintypes
import json
import sys
import threading
import time
from datetime import timedelta

from PyQt5.QtCore import QPointF, Qt, QTimer
from PyQt5.QtGui import QColor, QIcon, QPainter, QPen, QPixmap
from PyQt5.QtWidgets import QApplication, QMenu, QSystemTrayIcon, QWidget

from . import i18n, worktime, worktime_holidays, worktime_report
from .debuglog import debug_print
from .i18n import tr
from .paths import get_app_config_path

WM_ENDSESSION = 0x0016
WM_POWERBROADCAST, PBT_APMSUSPEND = 0x0218, 0x0004

WM_WTSSESSION_CHANGE = 0x02B1
WTS_SESSION_LOCK, WTS_SESSION_UNLOCK = 7, 8
TICK_MS = 30 * 1000
SAVE_INTERVAL = timedelta(minutes=3)  # 心跳最多每 3 分钟写一次盘；锁屏、关机时立即写


def screen_busy():
    """正在全屏或演示时返回 True，此时推迟弹窗。"""
    state = ctypes.c_int()
    if ctypes.windll.shell32.SHQueryUserNotificationState(ctypes.byref(state)) != 0:
        return False
    return state.value in (2, 3, 4)  # QUNS_BUSY、QUNS_RUNNING_D3D_FULL_SCREEN、QUNS_PRESENTATION_MODE


def session_locked():
    """当前会话是否锁屏；系统未给出状态时返回 None。"""
    class Info(ctypes.Structure):
        # WTSINFOEXW 的联合体按 8 字节对齐，会话编号从偏移 8 开始
        _fields_ = [('level', wintypes.DWORD), ('padding', wintypes.DWORD), ('session', wintypes.DWORD),
                    ('state', ctypes.c_int), ('flags', wintypes.LONG)]

    wtsapi = ctypes.WinDLL('wtsapi32')
    wtsapi.WTSQuerySessionInformationW.argtypes = (
        wintypes.HANDLE, wintypes.DWORD, ctypes.c_int, ctypes.POINTER(ctypes.c_void_p),
        ctypes.POINTER(wintypes.DWORD))
    wtsapi.WTSFreeMemory.argtypes = (ctypes.c_void_p,)
    buffer, size = ctypes.c_void_p(), wintypes.DWORD()
    if not wtsapi.WTSQuerySessionInformationW(None, 0xFFFFFFFF, 25, ctypes.byref(buffer), ctypes.byref(size)):
        return None
    try:
        if size.value < ctypes.sizeof(Info):
            return None
        return {0: True, 1: False}.get(Info.from_address(buffer.value).flags)
    finally:
        wtsapi.WTSFreeMemory(buffer)


def last_input_time():
    """最后一次键盘或鼠标输入的时刻：离开后电脑自动锁屏时，以真正停止操作的时间为准。"""
    class LastInput(ctypes.Structure):
        _fields_ = [('size', wintypes.UINT), ('ticks', wintypes.DWORD)]

    info = LastInput(ctypes.sizeof(LastInput))
    now = worktime.beijing_now()
    if not ctypes.windll.user32.GetLastInputInfo(ctypes.byref(info)):
        return now
    kernel32 = ctypes.WinDLL('kernel32')
    kernel32.GetTickCount.restype = wintypes.DWORD
    idle = (kernel32.GetTickCount() - info.ticks) & 0xFFFFFFFF
    return (now - timedelta(milliseconds=idle)).replace(microsecond=0)


def clock_icon():
    """托盘图标：蓝底白色时钟，在深色和浅色任务栏上都清楚。"""
    icon = QIcon()
    for size in (16, 20, 24, 32, 48):
        pixmap = QPixmap(size, size)
        pixmap.fill(Qt.transparent)
        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setPen(Qt.NoPen)
        painter.setBrush(QColor('#2563EB'))
        painter.drawEllipse(0, 0, size, size)
        painter.setPen(QPen(QColor('white'), max(1.6, size / 11), Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
        x = y = size / 2
        painter.drawPolyline(QPointF(x, y - size * 0.28), QPointF(x, y), QPointF(x + size * 0.2, y + size * 0.12))
        painter.end()
        icon.addPixmap(pixmap)
    return icon


class WorkTimeAgent(QWidget):
    """隐藏的顶层窗口：接收会话锁定 / 解锁和关机消息，合并写入工时记录。"""

    def __init__(self, store=None, clock=worktime.beijing_now, last_input=last_input_time, locked=session_locked,
                 logon=worktime.earliest_logon_today, busy=screen_busy,
                 update_holidays=worktime_holidays.update):
        super().__init__()
        self.setWindowTitle(worktime.agent_title())
        self.store = store or worktime.WorkTimeStore()
        self._clock, self._last_input, self._query_locked, self._busy = clock, last_input, locked, busy
        self._update_holidays, self._holidays_tried = update_holidays, None
        self._pending = {}
        self._saved = None
        self._signature = None
        self._reminder = None
        self._attendance = None
        self._report_failed = False
        self._dialog = None
        self._quit_message = worktime.quit_message()
        self.locked = bool(locked())
        self.data = self.store.load()
        if self.data.enabled:
            self.data = self.store.update(lambda data: data.raw.update(agent=worktime.agent_build()))
        self.tray = QSystemTrayIcon(clock_icon(), self)
        self.menu = QMenu()
        self._today_action = self.menu.addAction('')
        self._today_action.setEnabled(False)
        self.menu.addSeparator()
        self.menu.addAction(tr('打开工时记录'), self.show_dialog)
        self.menu.addAction(tr('打开本月月报'), self.open_month_report)
        self.menu.addAction(tr('打开 TabEx'), self.open_tabex)
        self.menu.addSeparator()
        self.menu.addAction(tr('退出（下次开机继续记录）'), self.quit)
        self.tray.setContextMenu(self.menu)
        self.tray.activated.connect(self._tray_activated)
        self.tray.messageClicked.connect(self.show_dialog)
        self.timer = QTimer(self)
        self.timer.timeout.connect(self.tick)
        self._start_recording(logon)

    def _start_recording(self, logon=worktime.earliest_logon_today):
        if not self.data.enabled:
            return
        now = self._clock()
        if not self.locked:
            if self.data.automatic(worktime.work_date(now))[0] is None:
                self._remember(logon(now))
            self._remember(now)
            self.flush()
        self.refresh()
        self.timer.start(TICK_MS)
        self.tray.show()

    def register_session_events(self):
        api = ctypes.WinDLL('wtsapi32')
        api.WTSRegisterSessionNotification.argtypes = (wintypes.HWND, wintypes.DWORD)
        # 开机早期服务未就绪时可能失败；tick() 会轮询锁屏状态兜底。
        return bool(api.WTSRegisterSessionNotification(int(self.winId()), 0))

    # ---------- 记录 ----------
    def _remember(self, moment):
        if moment is None:
            return
        day = worktime.work_date(moment)
        local = moment.astimezone(worktime.BEIJING)
        # 凌晨的时刻单独合并：它们可能属于前一天加班，不能被当天稍晚的时刻吞掉
        key = day, local.date() == day and local.hour < worktime.OVERTIME_LIMIT_HOUR
        first, last = self._pending.get(key, (moment, moment))
        self._pending[key] = min(first, moment), max(last, moment)

    def flush(self):
        """写入失败时保留在内存中，下次心跳重试。"""
        if not self._pending:
            return True
        moments = [moment for pair in self._pending.values() for moment in pair]
        try:
            self.data = self.store.observe(moments)
        except OSError as error:
            debug_print(f'[WorkTime] save failed, will retry: {error}')
            return False
        self._pending.clear()
        self._saved = max(moments)
        self._save_reports()
        return True

    def _save_reports(self):
        try:
            worktime_report.save_reports(self.store, self._clock())
            self._report_failed = False
        except OSError as error:
            debug_print(f'[WorkTime] report failed: {error}')
            if not self._report_failed:
                self._report_failed = True
                self.tray.showMessage(
                    tr('工时记录'), tr('记录已保存，但无法写入 HTML / TXT 文件：{}').format(error),
                    QSystemTrayIcon.Warning)

    def on_unlock(self):
        self.locked = False
        if self.data.enabled:
            self._remember(self._clock())
            self.flush()
            self.refresh()

    def on_lock(self):
        if self.data.enabled and not self.locked:
            self._remember(self._last_input())
            self.flush()
        self.locked = True

    def on_suspend(self):
        """睡眠前立即写盘：合盖或睡眠时未必锁屏，之后可能断电。唤醒后由 tick() 继续记录。"""
        if self.data.enabled and not self.locked:
            self._remember(self._last_input())
        self.flush()

    def tick(self):
        self._reload()
        if not self.data.enabled:
            self.stop_recording()
            return
        locked = self._query_locked()
        if locked is False and self.locked:
            self.on_unlock()
        elif locked is True and not self.locked:
            self.on_lock()
        elif not self.locked:
            moment = self._last_input()
            self._remember(moment)
            if (self._saved is None or moment - self._saved >= SAVE_INTERVAL
                    or worktime.work_date(moment) != worktime.work_date(self._saved)):
                self.flush()
        elif self._pending:
            self.flush()
        self.refresh()
        self._notify()
        self._check_attendance()
        self._check_holidays()

    def _check_holidays(self):
        """每周查询一次节假日安排；下载在后台线程进行，文件更新后由 _reload 读入。失败时 6 小时后重试。"""
        now = self._clock()
        if ((self._holidays_tried is not None and now - self._holidays_tried < timedelta(hours=6))
                or not worktime_holidays.update_due(self.store.holiday_path, now)):
            return
        self._holidays_tried = now
        threading.Thread(target=self._update_holidays, args=(self.store.holiday_path, now),
                         name='worktime-holidays', daemon=True).start()

    def _reload(self):
        signature = self.store.signature()
        if signature == self._signature:
            return
        try:
            self.data = self.store.load()
            self._signature = signature
        except OSError as error:
            debug_print(f'[WorkTime] reload failed: {error}')
            return
        if self.data.enabled:
            self._save_reports()

    # ---------- 界面 ----------
    def refresh(self):
        text = worktime_report.today_summary(self.data, self._clock())
        self._today_action.setText(text)
        self.tray.setToolTip(f"{tr('工时记录')}\n{text}")
        if self.data.enabled and not self.tray.isVisible():
            self.tray.show()

    def _notify(self):
        """工时满足后弹窗一次；当时锁屏、全屏或演示则等恢复后再弹。

        已提醒的下班时间写入数据文件，后台进程重启后不会重复提醒；改晚下班时间后会再提醒。"""
        now = self._clock()
        today = worktime.work_date(now)
        record = self.data.record(today)
        eligible = record is not None and not record.fixed_end and record.status(now) == worktime.DONE
        if self._reminder is not None and (self._reminder.day != today or not eligible):
            self._reminder.close()
        if self.locked or not eligible or not self.data.rules['notify']:
            return
        leave = record.leave_at.isoformat()
        notified = self.data.raw.get('notified')
        if (isinstance(notified, str) and notified >= leave) or self._busy():
            return
        self.data.raw['notified'] = leave
        try:
            self.data = self.store.update(lambda data: data.raw.update(notified=leave))
        except OSError as error:
            debug_print(f'[WorkTime] cannot save reminder state: {error}')
        self._show_reminder(record)

    def _show_reminder(self, record):
        from .worktime_dialog import LeaveReminder
        apply_preferences()
        if self._reminder is not None:
            self._reminder.close()
        reminder = self._reminder = LeaveReminder(record, self.data.rules_for(record.day))
        reminder.setAttribute(Qt.WA_DeleteOnClose, True)
        reminder.opened.connect(self.show_dialog)
        reminder.closed.connect(lambda: self._forget_reminder(reminder))
        reminder.present()

    def _forget_reminder(self, reminder):
        if self._reminder is reminder:
            self._reminder = None

    def _check_attendance(self):
        """工作日到岗后检查一次考勤（上月至今，很久没检查时从上次检查起）；休假回来也会一并列出。

        关闭窗口后当天不再弹出；未处理的日期下个工作日继续提醒。"""
        now = self._clock()
        today = worktime.work_date(now)
        if self._attendance is not None and self._attendance.day != today:
            self._attendance.reject()
        record = self.data.record(today)
        if (self._attendance is not None or self.locked or record is None or not record.workday
                or not self.data.rules['check'] or self.data.raw.get('checked') == today.isoformat()
                or not self.data.pending_issues(now) or self._busy()):
            return
        from .worktime_attendance import AttendanceDialog
        apply_preferences()
        dialog = self._attendance = AttendanceDialog(None, self.store, self._clock, quiet=True)
        dialog.setWindowIcon(clock_icon())
        dialog.changed.connect(self._save_reports)
        dialog.finished.connect(lambda _code: self._attendance_closed(dialog))
        dialog.present()

    def _attendance_closed(self, dialog):
        checked = dialog.day.isoformat()
        self.data.raw['checked'] = checked
        try:
            self.data = self.store.update(lambda data: data.raw.update(checked=checked))
        except OSError as error:
            debug_print(f'[WorkTime] cannot save check state: {error}')
        self._attendance = None
        dialog.deleteLater()

    def open_month_report(self):
        from .worktime_dialog import open_month_report
        apply_preferences()
        self.flush()
        today = worktime.work_date(self._clock())
        open_month_report(None, self.store, (today.year, today.month), self._clock())

    def _tray_activated(self, reason):
        if reason in (QSystemTrayIcon.Trigger, QSystemTrayIcon.DoubleClick):
            self.show_dialog()

    def show_dialog(self):
        from .worktime_dialog import WorkTimeDialog
        apply_preferences()
        self.flush()
        if self._dialog is None:
            self._dialog = WorkTimeDialog(None, self.store)
            self._dialog.setWindowIcon(clock_icon())
            self._dialog.setAttribute(Qt.WA_DeleteOnClose, True)
            self._dialog.changed.connect(self._dialog_changed)
            self._dialog.destroyed.connect(self._dialog_closed)
        self._dialog.present()

    def _dialog_changed(self):
        was_recording = self.timer.isActive()
        self._signature = None
        self._reload()
        if self.data.enabled and not was_recording:
            self._start_recording()
        elif not self.data.enabled and was_recording:
            self.stop_recording()
        else:
            self.refresh()

    def _dialog_closed(self):
        self._dialog = None
        if not self.data.enabled:
            self.quit()

    def stop_recording(self):
        """已在界面中关闭记录：若窗口正由本进程显示，等它关闭后再退出。"""
        self.timer.stop()
        self.tray.hide()
        self._pending.clear()
        if self._dialog is None:
            self.quit()

    def open_tabex(self):
        import os
        import subprocess
        command = worktime.agent_command()[:-1]
        try:
            subprocess.Popen(command, cwd=os.path.dirname(command[0]), close_fds=True,
                             env=dict(os.environ, PYINSTALLER_RESET_ENVIRONMENT='1'))
        except OSError as error:
            self.tray.showMessage('TabEx', str(error), QSystemTrayIcon.Warning)

    def quit(self):
        if self.data.enabled and not self.locked:
            self._remember(self._last_input())
        self.flush()
        self.tray.hide()
        QApplication.quit()

    def nativeEvent(self, event_type, message):
        try:
            msg = wintypes.MSG.from_address(int(message))
            if msg.message == WM_WTSSESSION_CHANGE:
                if msg.wParam == WTS_SESSION_UNLOCK:
                    self.on_unlock()
                elif msg.wParam == WTS_SESSION_LOCK:
                    self.on_lock()
            elif msg.message == WM_ENDSESSION and msg.wParam:
                self.on_lock()
            elif msg.message == WM_POWERBROADCAST and msg.wParam == PBT_APMSUSPEND:
                self.on_suspend()
            elif msg.message == self._quit_message:
                QTimer.singleShot(0, self.quit)
                return True, 0
        except Exception as error:
            debug_print(f'[WorkTime] native event failed: {error}')
        return super().nativeEvent(event_type, message)


def apply_preferences():
    """沿用 TabEx 当前的主题和语言。"""
    from . import theme
    try:
        with open(get_app_config_path('config.json'), 'r', encoding='utf-8') as source:
            config = json.load(source)
    except (OSError, ValueError):
        config = {}
    if not isinstance(config, dict):
        config = {}
    i18n._set_app_language(str(config.get('language') or 'zh'))
    theme.set_theme(str(config.get('theme') or 'system'))


def _claim_single_instance():
    """命名互斥体随进程退出自动释放；已有实例时返回 None。"""
    kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
    kernel32.CreateMutexW.argtypes = (ctypes.c_void_p, wintypes.BOOL, wintypes.LPCWSTR)
    kernel32.CreateMutexW.restype = wintypes.HANDLE
    handle = kernel32.CreateMutexW(None, False, 'Local\\' + worktime.agent_title())
    if handle and ctypes.get_last_error() == 183:  # ERROR_ALREADY_EXISTS
        kernel32.CloseHandle.argtypes = (wintypes.HANDLE,)
        kernel32.CloseHandle(handle)
        return None
    return handle or True


def main():
    mutex = _claim_single_instance()
    if mutex is None:
        return 0
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    app = QApplication(sys.argv[:1])
    app.setApplicationName('TabEx')
    app.setQuitOnLastWindowClosed(False)
    from . import theme
    app.setFont(theme.ui_font())
    i18n.install_qt_translator(app)
    apply_preferences()
    agent = None
    for attempt in range(6):
        try:
            agent = WorkTimeAgent()
            break
        except OSError as error:  # 开机时文件可能正被安全软件扫描
            debug_print(f'[WorkTime] start attempt {attempt + 1} failed: {error}')
            time.sleep(5)
    if agent is None:
        return 1
    if not agent.data.enabled:
        return 0
    agent.register_session_events()
    return app.exec_()
