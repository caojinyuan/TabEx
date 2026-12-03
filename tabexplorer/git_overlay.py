"""Low-priority, idle-only loading of Windows Shell overlay images."""

import ctypes
import ctypes.wintypes
import itertools
import os
import threading
import time

from PyQt5.QtCore import QObject, QRunnable, QThreadPool, QTimer, pyqtSignal

from .debuglog import debug_print
from .paths import is_slow_path


_POOL = None
_INSTALLED = None
_PRELOADED = set()
_MAX_PRELOADED = 2000
_IDLE_MS = 5000
_RETRY_MS = 2000
_MAX_CPU_PERCENT = 35.0
_CPU_SAMPLE = None
_CPU_LAST_PERCENT = None


class _LastInputInfo(ctypes.Structure):
    _fields_ = [('cbSize', ctypes.wintypes.UINT), ('dwTime', ctypes.wintypes.DWORD)]


class _ShellFileInfo(ctypes.Structure):
    _fields_ = [
        ('hIcon', ctypes.wintypes.HICON),
        ('iIcon', ctypes.c_int),
        ('dwAttributes', ctypes.wintypes.DWORD),
        ('szDisplayName', ctypes.c_wchar * 260),
        ('szTypeName', ctypes.c_wchar * 80),
    ]


def _installed():
    global _INSTALLED
    if _INSTALLED is None:
        import winreg
        try:
            with winreg.OpenKey(
                    winreg.HKEY_LOCAL_MACHINE,
                    r'SOFTWARE\Classes\CLSID\{C5994560-53D9-4125-87C9-F193FC689CB2}'):
                _INSTALLED = True
        except FileNotFoundError:
            _INSTALLED = False
        except OSError as error:
            debug_print(f"[GitOverlay] Cannot check Shell extension: {error}")
            return False
    return _INSTALLED


def _input_idle():
    user32 = ctypes.WinDLL('user32', use_last_error=True)
    kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
    user32.GetLastInputInfo.argtypes = [ctypes.POINTER(_LastInputInfo)]
    user32.GetLastInputInfo.restype = ctypes.wintypes.BOOL
    kernel32.GetTickCount.restype = ctypes.wintypes.DWORD
    info = _LastInputInfo(ctypes.sizeof(_LastInputInfo), 0)
    if not user32.GetLastInputInfo(ctypes.byref(info)):
        raise ctypes.WinError(ctypes.get_last_error())
    elapsed = (kernel32.GetTickCount() - info.dwTime) & 0xFFFFFFFF
    return _IDLE_MS <= elapsed < 0x80000000


def _cpu_percent():
    global _CPU_SAMPLE, _CPU_LAST_PERCENT
    kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
    kernel32.GetSystemTimes.argtypes = [ctypes.POINTER(ctypes.wintypes.FILETIME)] * 3
    kernel32.GetSystemTimes.restype = ctypes.wintypes.BOOL
    idle, kernel, user = (ctypes.wintypes.FILETIME() for _ in range(3))
    if not kernel32.GetSystemTimes(ctypes.byref(idle), ctypes.byref(kernel), ctypes.byref(user)):
        raise ctypes.WinError(ctypes.get_last_error())

    def value(item):
        return (item.dwHighDateTime << 32) | item.dwLowDateTime

    current = (time.monotonic(), value(idle), value(kernel) + value(user))
    previous = _CPU_SAMPLE
    if previous is None:
        _CPU_SAMPLE = current
        return None
    if current[0] - previous[0] < 1:
        return _CPU_LAST_PERCENT
    _CPU_SAMPLE = current
    total = current[2] - previous[2]
    if total <= 0:
        _CPU_LAST_PERCENT = None
        return None
    _CPU_LAST_PERCENT = max(0.0, min(100.0, 100.0 * (1.0 - (current[1] - previous[1]) / total)))
    return _CPU_LAST_PERCENT


def _system_idle(max_cpu=_MAX_CPU_PERCENT):
    try:
        if not _input_idle():
            return False
        cpu = _cpu_percent()
        return cpu is not None and cpu <= max_cpu
    except OSError as error:
        debug_print(f"[GitOverlay] Cannot determine system idle state: {error}")
        return False


def _pool():
    global _POOL
    if _POOL is None:
        _POOL = QThreadPool()
        _POOL.setMaxThreadCount(1)
    return _POOL


def _preload(path, cancelled):
    shell32 = ctypes.WinDLL('shell32', use_last_error=True)
    user32 = ctypes.WinDLL('user32', use_last_error=True)
    get_info = shell32.SHGetFileInfoW
    get_info.argtypes = [ctypes.c_wchar_p, ctypes.wintypes.DWORD,
                         ctypes.POINTER(_ShellFileInfo), ctypes.c_uint, ctypes.c_uint]
    get_info.restype = ctypes.c_void_p
    user32.DestroyIcon.argtypes = [ctypes.wintypes.HICON]
    user32.DestroyIcon.restype = ctypes.wintypes.BOOL

    def query(item):
        if cancelled.is_set() or not _input_idle():
            return None
        info = _ShellFileInfo()
        result = get_info(item, 0, ctypes.byref(info), ctypes.sizeof(info), 0x141)
        if info.hIcon and not user32.DestroyIcon(info.hIcon):
            raise ctypes.WinError(ctypes.get_last_error())
        if not result:
            raise OSError(f"SHGetFileInfoW failed for {item}")
        return (info.iIcon >> 24) & 0xFF

    index = query(path)
    if index is None:
        return None
    if index > 4:
        return True
    has_overlay = bool(index)
    with os.scandir(path) as entries:
        checked = 0
        for entry in itertools.islice(entries, 32):
            if cancelled.is_set():
                return None
            if entry.name.lower().endswith(('.exe', '.msi', '.dll')):
                continue
            index = query(entry.path)
            if index is None:
                return None
            has_overlay = has_overlay or bool(index)
            if index > 4:
                return True
            checked += 1
            if checked >= 3:
                break
    return has_overlay


class _Signals(QObject):
    done = pyqtSignal(str, int, object, bool)


class _Preload(QRunnable):
    def __init__(self, path, generation, cancelled, signals):
        super().__init__()
        self.path = path
        self.generation = generation
        self.cancelled = cancelled
        self.signals = signals

    def run(self):
        started = time.monotonic()
        loaded = None
        failed = True
        initialized = False
        background = False
        try:
            if self.cancelled.is_set() or not _input_idle():
                failed = False
                return
            kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
            kernel32.GetCurrentThread.restype = ctypes.wintypes.HANDLE
            kernel32.SetThreadPriority.argtypes = [ctypes.wintypes.HANDLE, ctypes.c_int]
            kernel32.SetThreadPriority.restype = ctypes.wintypes.BOOL
            if not kernel32.SetThreadPriority(kernel32.GetCurrentThread(), 0x00010000):
                raise ctypes.WinError(ctypes.get_last_error())
            background = True
            import pythoncom
            import pywintypes
            try:
                pythoncom.CoInitialize()
            except pywintypes.com_error as error:
                raise OSError(f"COM initialization failed: {error}") from error
            initialized = True
            loaded = _preload(self.path, self.cancelled)
            failed = False
        except (OSError, ImportError) as error:
            failed = True
            debug_print(f"[GitOverlay] Preload failed: {error}")
        finally:
            if initialized:
                pythoncom.CoUninitialize()
            if background and not kernel32.SetThreadPriority(kernel32.GetCurrentThread(), 0x00020000):
                failed = True
                debug_print(f"[GitOverlay] Cannot restore thread priority: {ctypes.WinError(ctypes.get_last_error())}")
            debug_print(f"[GitOverlay] Preload finished in {(time.monotonic() - started) * 1000:.0f}ms "
                        f"(loaded={loaded}, failed={failed})")
            try:
                self.signals.done.emit(self.path, self.generation, loaded, failed)
            except RuntimeError:
                pass


class GitOverlayCoordinator(QObject):
    """Only preload for the current visible view; never synchronously refresh it."""

    def __init__(self, widget):
        super().__init__(widget)
        self.widget = widget
        self.path = ''
        self.generation = 0
        self.cancelled = None
        self.inflight = False
        self.ready = False
        self.signals = _Signals(self)
        self.signals.done.connect(self._done)
        self.timer = QTimer(self)
        self.timer.setSingleShot(True)
        self.timer.timeout.connect(self._run_when_idle)

    def schedule(self, path):
        self.cancel()
        if not path or path.startswith(('shell:', '::')) or is_slow_path(path) or not _installed():
            return
        self.path = os.path.normpath(path)
        self.generation = self.widget._nav_generation
        self.ready = os.path.normcase(self.path) in _PRELOADED
        self.timer.start(_RETRY_MS)

    def cancel(self):
        self.timer.stop()
        self.path = ''
        self.ready = False
        if self.cancelled is not None:
            self.cancelled.set()

    def _current(self):
        return (bool(self.path) and self.widget.isVisible()
                and self.widget._browser is not None
                and not self.widget._pending_path
                and self.widget._resolving_generation is None
                and self.generation == self.widget._nav_generation
                and os.path.normcase(self.path) == os.path.normcase(
                    os.path.normpath(self.widget._url_to_path(self.widget._location_url))))

    def _run_when_idle(self):
        if not self._current():
            return
        if not _system_idle() or self.inflight:
            self.timer.start(_RETRY_MS)
            return
        if self.ready:
            if self._redraw():
                self.path = ''
                self.ready = False
            return
        self.cancelled = threading.Event()
        self.inflight = True
        worker = _Preload(self.path, self.generation, self.cancelled, self.signals)
        try:
            started = _pool().tryStart(worker)
        except RuntimeError as error:
            debug_print(f"[GitOverlay] Cannot start preload: {error}")
            started = False
        if not started:
            self.inflight = False
            self.cancelled = None
            self.timer.start(_RETRY_MS)
        else:
            debug_print("[GitOverlay] Idle preload started")

    def _done(self, path, generation, loaded, failed):
        self.inflight = False
        cancelled = self.cancelled is None or self.cancelled.is_set()
        self.cancelled = None
        if loaded and not cancelled:
            if len(_PRELOADED) >= _MAX_PRELOADED:
                _PRELOADED.clear()
            _PRELOADED.add(os.path.normcase(path))
        if path != self.path or generation != self.generation or not self._current():
            return
        if failed:
            self.path = ''
            return
        if cancelled or loaded is None:
            self.timer.start(_RETRY_MS)
            return
        self.ready = True
        self.timer.start(_RETRY_MS)

    def _redraw(self):
        try:
            user32 = ctypes.WinDLL('user32', use_last_error=True)
            callback_type = ctypes.WINFUNCTYPE(ctypes.wintypes.BOOL, ctypes.wintypes.HWND,
                                               ctypes.wintypes.LPARAM)
            user32.EnumChildWindows.argtypes = [ctypes.wintypes.HWND, callback_type, ctypes.wintypes.LPARAM]
            user32.EnumChildWindows.restype = ctypes.wintypes.BOOL
            user32.GetClassNameW.argtypes = [ctypes.wintypes.HWND, ctypes.c_wchar_p, ctypes.c_int]
            user32.GetClassNameW.restype = ctypes.c_int
            user32.RedrawWindow.argtypes = [ctypes.wintypes.HWND, ctypes.c_void_p,
                                            ctypes.c_void_p, ctypes.wintypes.UINT]
            user32.RedrawWindow.restype = ctypes.wintypes.BOOL
            target = []

            def find_view(hwnd, _param):
                name = ctypes.create_unicode_buffer(64)
                if user32.GetClassNameW(hwnd, name, len(name)) and name.value == 'SHELLDLL_DefView':
                    target.append(hwnd)
                    return False
                return True

            user32.EnumChildWindows(int(self.widget.winId()), callback_type(find_view), 0)
            if not target:
                debug_print("[GitOverlay] Cannot find the Shell view to redraw")
                return False
            if not user32.RedrawWindow(target[0], None, None, 0x0081):
                raise ctypes.WinError(ctypes.get_last_error())
            debug_print("[GitOverlay] Asynchronous Shell view redraw requested")
        except (OSError, RuntimeError) as error:
            debug_print(f"[GitOverlay] RedrawWindow failed: {error}")
            return False
        return True
