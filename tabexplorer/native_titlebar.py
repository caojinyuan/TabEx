"""Windows 客户区标题栏，保留原生窗口框架和系统按钮。"""

import ctypes
import ctypes.wintypes as wt
import sys
import weakref

from PyQt5.QtCore import QAbstractNativeEventFilter, QPoint, QTimer
from PyQt5.QtWidgets import QApplication

from .debuglog import debug_print


class _TitleBarInfo(ctypes.Structure):
    _fields_ = [('size', wt.DWORD), ('title', wt.RECT),
                ('states', wt.DWORD * 6), ('rects', wt.RECT * 6)]


class _Margins(ctypes.Structure):
    _fields_ = [('left', ctypes.c_int), ('right', ctypes.c_int),
                ('top', ctypes.c_int), ('bottom', ctypes.c_int)]


def supported():
    if sys.platform != 'win32' or QApplication.platformName() != 'windows':
        return False
    try:
        user32 = ctypes.windll.user32
        user32.GetDpiForWindow
        user32.GetSystemMetricsForDpi
        enabled = wt.BOOL()
        status = ctypes.windll.dwmapi.DwmIsCompositionEnabled(ctypes.byref(enabled))
    except (AttributeError, OSError) as error:
        debug_print(f'Native titlebar unavailable: {error}')
        return False
    if status or not enabled.value:
        debug_print(f'DWM composition unavailable: {status}')
        return False
    return True


def start_native_window_drag(widget):
    """通过 Win32 原生标题栏拖动移动主窗口（支持 Aero Snap、多屏 DPI 与最大化自动还原）。"""
    if widget is None:
        return False
    win = widget.window()
    if win is None:
        return False
    if sys.platform == 'win32':
        try:
            hwnd = int(win.winId())
            user32 = ctypes.windll.user32
            user32.ReleaseCapture()
            user32.SendMessageW(hwnd, 0x00A1, 2, 0)  # WM_NCLBUTTONDOWN, HTCAPTION
            return True
        except Exception as error:
            debug_print(f'Native window drag failed: {error}')
    handle = win.windowHandle()
    if handle is not None and hasattr(handle, 'startSystemMove'):
        return bool(handle.startSystemMove())
    return False


class NativeTitlebar(QAbstractNativeEventFilter):
    def __init__(self, window):
        super().__init__()
        self.window = weakref.ref(window)
        self.hwnd = int(window.winId())
        self.enabled = False
        self._last_error = None
        self.user32 = ctypes.WinDLL('user32', use_last_error=True)
        self.dwm = ctypes.WinDLL('dwmapi', use_last_error=True)
        self.user32.SendMessageW.argtypes = [wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM]
        self.user32.SendMessageW.restype = ctypes.c_ssize_t
        self.user32.GetWindowRect.argtypes = [wt.HWND, ctypes.POINTER(wt.RECT)]
        self.user32.GetWindowRect.restype = wt.BOOL
        self.user32.ScreenToClient.argtypes = [wt.HWND, ctypes.POINTER(wt.POINT)]
        self.user32.ScreenToClient.restype = wt.BOOL
        self.user32.GetDpiForWindow.argtypes = [wt.HWND]
        self.user32.GetDpiForWindow.restype = wt.UINT
        self.user32.GetSystemMetricsForDpi.argtypes = [ctypes.c_int, wt.UINT]
        self.user32.GetSystemMetricsForDpi.restype = ctypes.c_int
        self.user32.IsZoomed.argtypes = [wt.HWND]
        self.user32.IsZoomed.restype = wt.BOOL
        self.user32.IsChild.argtypes = [wt.HWND, wt.HWND]
        self.user32.IsChild.restype = wt.BOOL
        self.user32.SetWindowPos.argtypes = [wt.HWND, wt.HWND, ctypes.c_int, ctypes.c_int,
                                            ctypes.c_int, ctypes.c_int, wt.UINT]
        self.user32.SetWindowPos.restype = wt.BOOL
        self.dwm.DwmExtendFrameIntoClientArea.argtypes = [wt.HWND, ctypes.POINTER(_Margins)]
        self.app = QApplication.instance()
        self.app.installNativeEventFilter(self)
        window.destroyed.connect(self.dispose)
        window.windowHandle().screenChanged.connect(self._screen_changed)

    def start(self):
        self._extend_frame()
        self.enabled = True
        if not self.user32.SetWindowPos(self.hwnd, None, 0, 0, 0, 0, 0x0027):
            self.enabled = False
            raise ctypes.WinError(ctypes.get_last_error())
        self.update_caption_width()

    def _extend_frame(self):
        window = self.window()
        margins = _Margins(0, 0, round(window.titlebar_widget.height() * window.devicePixelRatioF()), 0)
        status = self.dwm.DwmExtendFrameIntoClientArea(self.hwnd, ctypes.byref(margins))
        if status:
            raise OSError('DwmExtendFrameIntoClientArea failed: %s' % status)

    def _screen_changed(self, _screen):
        QTimer.singleShot(0, self._refresh_screen)

    def _refresh_screen(self):
        if self.enabled and self.window() is not None:
            try:
                self._extend_frame()
                self.update_caption_width()
            except OSError as error:
                self._report_error(error)

    def _report_error(self, error):
        message = str(error)
        if message != self._last_error:
            debug_print(f'Native titlebar failed: {message}')
            self._last_error = message

    def dispose(self):
        self.enabled = False
        if self.app is not None:
            self.app.removeNativeEventFilter(self)
            self.app = None

    def _frame_size(self):
        dpi = self.user32.GetDpiForWindow(self.hwnd)
        if not dpi:
            raise ctypes.WinError(ctypes.get_last_error())
        padding = self.user32.GetSystemMetricsForDpi(92, dpi)
        return (self.user32.GetSystemMetricsForDpi(32, dpi) + padding,
                self.user32.GetSystemMetricsForDpi(33, dpi) + padding)

    def _caption_info(self):
        info = _TitleBarInfo()
        info.size = ctypes.sizeof(info)
        self.user32.SendMessageW(self.hwnd, 0x033F, 0, ctypes.addressof(info))
        return info

    def update_caption_width(self):
        window = self.window()
        if window is None or not self.enabled:
            return
        info = self._caption_info()
        rect = wt.RECT()
        if not self.user32.GetWindowRect(self.hwnd, ctypes.byref(rect)):
            self._report_error(ctypes.WinError(ctypes.get_last_error()))
            return
        left = info.rects[2].left
        if info.rects[2].right > left and rect.left < left < rect.right:
            width = (rect.right - left) / window.devicePixelRatioF()
            window.caption_button_space.setFixedWidth(int(width + 0.999))

    def nativeEventFilter(self, event_type, message):
        if not self.enabled or bytes(event_type) != b'windows_generic_MSG':
            return False, 0
        msg = wt.MSG.from_address(int(message))
        try:
            if msg.hWnd == self.hwnd and msg.message == 0x0083 and msg.wParam:
                rect = ctypes.cast(msg.lParam, ctypes.POINTER(wt.RECT))[0]
                frame_x, frame_y = self._frame_size()
                rect.left += frame_x
                rect.right -= frame_x
                if self.user32.IsZoomed(self.hwnd):
                    rect.top += frame_y
                rect.bottom -= frame_y
                return True, 0
            if msg.message == 0x0084:
                if msg.hWnd == self.hwnd:
                    return self._hit_test(msg.lParam)
                if self.user32.IsChild(self.hwnd, msg.hWnd):
                    handled, _result = self._hit_test(msg.lParam)
                    if handled:
                        return True, -1  # HTTRANSPARENT: continue to the parent window.
        except (OSError, ValueError) as error:
            self._report_error(error)
        return False, 0

    def _hit_test(self, lparam):
        window = self.window()
        if window is None:
            return False, 0
        x = ctypes.c_short(lparam & 0xFFFF).value
        y = ctypes.c_short((lparam >> 16) & 0xFFFF).value
        rect = wt.RECT()
        if not self.user32.GetWindowRect(self.hwnd, ctypes.byref(rect)):
            raise ctypes.WinError(ctypes.get_last_error())
        if not (rect.left <= x < rect.right and rect.top <= y < rect.bottom):
            return False, 0
        if not self.user32.IsZoomed(self.hwnd):
            fx, fy = self._frame_size()
            left, right = x < rect.left + fx, x >= rect.right - fx
            top, bottom = y < rect.top + fy, y >= rect.bottom - fy
            if top:
                return True, 13 if left else 14 if right else 12
            if bottom:
                return True, 16 if left else 17 if right else 15
            if left or right:
                return True, 10 if left else 11
        info = self._caption_info()
        for index, result in ((2, 8), (3, 9), (5, 20)):
            button = info.rects[index]
            if button.left <= x < button.right and button.top <= y < button.bottom:
                return True, result
        point = wt.POINT(x, y)
        if not self.user32.ScreenToClient(self.hwnd, ctypes.byref(point)):
            raise ctypes.WinError(ctypes.get_last_error())
        scale = window.devicePixelRatioF()
        child = window.childAt(QPoint(int(point.x / scale), int(point.y / scale)))
        drag_targets = (
            window.titlebar_widget,
            window.titlebar_drag_space,
            getattr(window, 'titlebar_right_drag_space', None),
            window.titlebar_tools,
            window.toolbar_scroll.viewport(),
        )
        if child in drag_targets:
            return True, 2
        return False, 0
