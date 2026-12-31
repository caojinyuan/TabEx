"""嵌入 Windows 资源管理器视图（IExplorerBrowser）及 Shell 路径工具。"""

import ctypes.wintypes
import os
import time
from urllib.parse import quote

from PyQt5.QtCore import (
    pyqtSignal, QAbstractNativeEventFilter, QDir, QEvent, QObject, QPoint, QRect, Qt, QThread, QTimer,
)
from PyQt5.QtGui import QColor, QPainter
from PyQt5.QtWidgets import QSizePolicy, QWidget

from . import theme as _theme
from .i18n import tr
from . import debuglog as _debuglog
from .debuglog import dbg_exc, debug_print
from .git_overlay import GitOverlayCoordinator
from .paths import is_slow_path, is_zip_shell_path
from .shell_operations import (
    browse_ieb_pidl, capture_view_state, refresh_ieb_shell_view, restore_view_state, translate_ieb_accelerator,
)
from .system import _retain_thread_until_finished
from .hotkeys import _hotkey_reserved_combos


class _PidlResolver(QThread):
    """后台解析 shell 绝对 PIDL。

    SHParseDisplayName 对网络/UNC/映射盘是同步阻塞调用，若在 UI 线程执行会冻结
    整个 Qt 事件循环——表现为“一个慢标签把所有标签/窗口都卡住”。本线程在后台完成
    解析，把解析出的绝对 PIDL（进程内有效、非 COM 接口指针，可跨线程传递并用
    CoTaskMemFree 释放）通过信号回传 UI 线程，由 UI 线程调用 BrowseToIDList 导航。
    """
    resolved = pyqtSignal(str, object, int, int)  # path, pidl(int|None), hr, generation

    def __init__(self, path, generation, parent=None):
        super().__init__(parent)
        self._path = path
        self._generation = generation

    def run(self):
        import ctypes
        pidl_val = None
        hr = -1
        co_init = False
        try:
            try:
                # 后台线程需自备 COM 环境；COINIT_APARTMENTTHREADED = 0x2
                ctypes.windll.ole32.CoInitializeEx(None, 0x2)
                co_init = True
            except Exception:
                pass
            _spdn = ctypes.windll.shell32.SHParseDisplayName
            _spdn.restype = ctypes.c_long
            _spdn.argtypes = [
                ctypes.c_wchar_p, ctypes.c_void_p,
                ctypes.POINTER(ctypes.c_void_p),
                ctypes.c_ulong, ctypes.POINTER(ctypes.c_ulong),
            ]
            pidl = ctypes.c_void_p(0)
            sfgao = ctypes.c_ulong(0)
            hr = _spdn(self._path, None, ctypes.byref(pidl), 0, ctypes.byref(sfgao))
            if hr == 0 and pidl.value:
                pidl_val = pidl.value  # 绝对 PIDL：跨线程有效
        except Exception as e:
            debug_print(f"[PidlResolver] error for '{self._path}': {e}")
            hr = -1
        finally:
            if co_init:
                try:
                    ctypes.windll.ole32.CoUninitialize()
                except Exception:
                    pass
        self.resolved.emit(self._path, pidl_val, int(hr), self._generation)


# ─────────────────────────────────────────────────────────────────────────────
# IExplorerBrowser-based file view
# Hosts the real Windows Explorer shell component (IExplorerBrowser COM) which
# uses the native Shell view rather than the legacy WebBrowser ActiveX control.
# ─────────────────────────────────────────────────────────────────────────────
_COMTYPES_AVAILABLE = False
try:
    import comtypes
    import comtypes.client
    from comtypes import GUID, HRESULT, IUnknown, COMMETHOD
    _COMTYPES_AVAILABLE = True
except ImportError:
    pass

if _COMTYPES_AVAILABLE:
    class _FOLDERSETTINGS(ctypes.Structure):
        _fields_ = [("ViewMode", ctypes.c_uint), ("fFlags", ctypes.c_uint)]

    class _IExplorerBrowserEvents(IUnknown):
        _iid_ = GUID("{361BBDC7-E6EE-4E13-BE58-58E2240C810F}")
        _methods_ = [
            COMMETHOD([], HRESULT, 'OnNavigationPending',
                      (['in'], ctypes.c_void_p, 'pidlFolder')),
            COMMETHOD([], HRESULT, 'OnViewCreated',
                      (['in'], ctypes.POINTER(IUnknown), 'psv')),
            COMMETHOD([], HRESULT, 'OnNavigationComplete',
                      (['in'], ctypes.c_void_p, 'pidlFolder')),
            COMMETHOD([], HRESULT, 'OnNavigationFailed',
                      (['in'], ctypes.c_void_p, 'pidlFolder')),
        ]

    class _IExplorerBrowser(IUnknown):
        _iid_ = GUID("{DFD3B6B5-C10C-4BE9-85F6-A66969F402F6}")
        _methods_ = [
            COMMETHOD([], HRESULT, 'Initialize',
                      (['in'], ctypes.wintypes.HWND, 'hwndParent'),
                      (['in'], ctypes.POINTER(ctypes.wintypes.RECT), 'prc'),
                      (['in'], ctypes.POINTER(_FOLDERSETTINGS), 'pfs')),
            COMMETHOD([], HRESULT, 'Destroy'),
            COMMETHOD([], HRESULT, 'SetRect',
                      (['in'], ctypes.c_void_p, 'phdwp'),
                      (['in'], ctypes.wintypes.RECT, 'rcBrowser')),
            COMMETHOD([], HRESULT, 'SetPropertyBag',
                      (['in'], ctypes.c_wchar_p, 'pszPropertyBag')),
            COMMETHOD([], HRESULT, 'SetEmptyText',
                      (['in'], ctypes.c_wchar_p, 'pszEmptyText')),
            COMMETHOD([], HRESULT, 'SetFolderSettings',
                      (['in'], ctypes.POINTER(_FOLDERSETTINGS), 'pfs')),
            COMMETHOD([], HRESULT, 'Advise',
                      (['in'], ctypes.POINTER(_IExplorerBrowserEvents), 'psbe'),
                      (['out'], ctypes.POINTER(ctypes.c_ulong), 'pdwCookie')),
            COMMETHOD([], HRESULT, 'Unadvise',
                      (['in'], ctypes.c_ulong, 'dwCookie')),
            COMMETHOD([], HRESULT, 'SetOptions',
                      (['in'], ctypes.c_uint, 'dwFlag')),
            COMMETHOD([], HRESULT, 'GetOptions',
                      (['out'], ctypes.POINTER(ctypes.c_uint), 'pdwFlag')),
            COMMETHOD([], HRESULT, 'BrowseToIDList',
                      (['in'], ctypes.c_void_p, 'pidl'),
                      (['in'], ctypes.c_uint, 'uFlags')),
            COMMETHOD([], HRESULT, 'BrowseToObject',
                      (['in'], ctypes.POINTER(IUnknown), 'punk'),
                      (['in'], ctypes.c_uint, 'uFlags')),
            COMMETHOD([], HRESULT, 'FillFromObject',
                      (['in'], ctypes.POINTER(IUnknown), 'punk'),
                      (['in'], ctypes.c_uint, 'dwFlags')),
            COMMETHOD([], HRESULT, 'RemoveAll'),
            COMMETHOD([], HRESULT, 'GetCurrentView',
                      (['in'], ctypes.POINTER(GUID), 'riid'),
                      (['out'], ctypes.POINTER(ctypes.c_void_p), 'ppv')),
        ]

    _CLSID_ExplorerBrowser = GUID("{71F96385-DDD6-48D3-A0C1-AE06E8B055FB}")

    class _IObjectWithSite(IUnknown):
        _iid_ = GUID("{FC4801A3-2BA9-11CF-A229-00AA003D7352}")
        _methods_ = [
            COMMETHOD([], HRESULT, 'SetSite',
                      (['in'], ctypes.POINTER(IUnknown), 'pUnkSite')),
            COMMETHOD([], HRESULT, 'GetSite',
                      (['in'], ctypes.POINTER(GUID), 'riid'),
                      (['out'], ctypes.POINTER(ctypes.c_void_p), 'ppvSite')),
        ]

    class _IServiceProvider(IUnknown):
        _iid_ = GUID("{6D5140C1-7436-11CE-8034-00AA006009FA}")
        _methods_ = [
            COMMETHOD([], HRESULT, 'QueryService',
                      (['in'], ctypes.POINTER(GUID), 'guidService'),
                      (['in'], ctypes.POINTER(GUID), 'riid'),
                      (['out'], ctypes.POINTER(ctypes.c_void_p), 'ppvObject')),
        ]

    class _IExplorerPaneVisibility(IUnknown):
        _iid_ = GUID("{E07010EC-BC17-44C0-97B0-46C7C95B9EDC}")
        _methods_ = [
            COMMETHOD([], HRESULT, 'GetPaneState',
                      (['in'], ctypes.POINTER(GUID), 'ep'),
                      (['out'], ctypes.POINTER(ctypes.c_uint), 'peps')),
        ]

    # 旧式命令模块（组织 / 包含到库中 / 共享 / 新建文件夹 / 视图切换）的窗格 ID
    _HIDDEN_EXPLORER_PANES = frozenset(GUID(value) for value in (
        "{D9745868-CA5F-4A76-91CD-F5A129FBB076}",  # EP_Commands
        "{72E81700-E3EC-4660-BF24-3C3B7B648806}",  # EP_Commands_Organize
        "{21F7C32D-EEAA-439B-BB51-37B96FD6A943}",  # EP_Commands_View
    ))
    _EPS_DONTCARE = 0x0
    _EPS_DEFAULT_OFF = 0x2
    _EPS_FORCE = 0x20000

    class _PaneVisibilitySite(comtypes.COMObject):
        """IExplorerBrowser 的站点：隐藏 Windows 7 风格命令栏，与 TabEx 自己的工具栏不重复。"""
        _com_interfaces_ = [_IServiceProvider, _IExplorerPaneVisibility]

        def QueryService(self, this, guidService, riid, ppvObject):
            if guidService and guidService[0] == _IExplorerPaneVisibility._iid_:
                return self.IUnknown_QueryInterface(None, riid, ppvObject)
            if ppvObject:
                ppvObject[0] = None
            return -2147467262  # E_NOINTERFACE

        def GetPaneState(self, this, ep, peps):
            hidden = bool(ep) and ep[0] in _HIDDEN_EXPLORER_PANES
            peps[0] = (_EPS_DEFAULT_OFF | _EPS_FORCE) if hidden else _EPS_DONTCARE
            return 0

    class _NavEventSink(comtypes.COMObject):
        """IExplorerBrowserEvents sink – receives navigation-complete callbacks."""
        _com_interfaces_ = [_IExplorerBrowserEvents]

        def __init__(self, on_complete, on_failed=None):
            super().__init__()
            self._on_complete = on_complete
            self._on_failed = on_failed

        def OnNavigationPending(self, pidlFolder):
            return 0  # S_OK

        def OnViewCreated(self, psv):
            return 0  # S_OK

        def OnNavigationComplete(self, pidlFolder):
            # DIAGNOSTIC: this is the raw COM navigation event. If this line
            # stops printing after a minimize/restore while in-shell navigation
            # still visibly happens, the COM event sink has gone deaf (which
            # would leave current_path / _location_url permanently stale).
            debug_print("[IEB NavSink] OnNavigationComplete fired (COM event alive)")
            try:
                if pidlFolder and self._on_complete:
                    _fn = ctypes.windll.shell32.SHGetPathFromIDListW
                    _fn.restype  = ctypes.c_bool
                    _fn.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p]
                    buf = ctypes.create_unicode_buffer(32768)
                    if _fn(pidlFolder, buf):
                        path = buf.value
                        if path:
                            debug_print(f"[IEB NavSink] resolved path: {path}")
                            self._on_complete(path)
                    else:
                        get_name = ctypes.windll.shell32.SHGetNameFromIDList
                        get_name.restype = ctypes.c_long
                        get_name.argtypes = [ctypes.c_void_p, ctypes.c_uint, ctypes.POINTER(ctypes.c_void_p)]
                        name = ctypes.c_void_p()
                        hr = get_name(pidlFolder, 0x80028000, ctypes.byref(name))
                        if name.value:
                            try:
                                if hr == 0:
                                    path = ctypes.wstring_at(name.value)
                                    if is_zip_shell_path(path):
                                        debug_print(f"[IEB NavSink] resolved ZIP path: {path}")
                                        self._on_complete(path)
                            finally:
                                ctypes.windll.ole32.CoTaskMemFree(name)
                        elif hr:
                            debug_print(f"[IEB NavSink] SHGetNameFromIDList failed hr=0x{hr & 0xFFFFFFFF:08x}")
            except Exception:
                dbg_exc("IExplorerBrowser.OnNavigationComplete")
            return 0  # S_OK

        def OnNavigationFailed(self, pidlFolder):
            try:
                if pidlFolder and self._on_failed:
                    _fn = ctypes.windll.shell32.SHGetPathFromIDListW
                    _fn.restype  = ctypes.c_bool
                    _fn.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p]
                    buf = ctypes.create_unicode_buffer(32768)
                    if _fn(pidlFolder, buf) and buf.value:
                        debug_print(f"[IEB NavSink] navigation failed: {buf.value}")
                        self._on_failed(buf.value)
            except Exception:
                pass
            return 0  # S_OK


def _file_url_to_path(url):
    """file: URL 转 Windows 路径，兼容 file:///C:/x、file://server/share、file:\\\\server\\share 等写法。"""
    from urllib.parse import unquote
    stripped = unquote(str(url)[5:].lstrip('/\\')).replace('/', '\\')
    if not stripped:
        return ''
    if len(stripped) >= 2 and stripped[1] == ':':
        return stripped
    return '\\\\' + stripped


_EXPLORER_CLSID_PATHS = {
    '{20D04FE0-3AEA-1069-A2D8-08002B30309D}': 'shell:MyComputerFolder',  # 此电脑
    '{F02C1A0D-BE21-4350-88B0-7367FC96EF3C}': 'shell:NetworkPlacesFolder',  # 网络
    '{031E4825-7B94-4DC3-B131-E946B44C8DD5}': 'shell:Libraries',  # 库
}


def _explorer_location_to_path(location, location_name=None):
    """把 Explorer 窗口的 LocationURL / LocationName 转成可嵌入的路径；无法识别时返回主目录。"""
    if location_name and location_name in (tr('控制面板'), 'Control Panel'):
        return 'shell:ControlPanelFolder'
    if location:
        if location.lower().startswith('file:'):
            return _file_url_to_path(location) or QDir.homePath()
        if '::' in location:
            upper = location.upper()
            for clsid, shell_path in _EXPLORER_CLSID_PATHS.items():
                if clsid in upper:
                    return shell_path
            debug_print("[Explorer Monitor] Unknown CLSID, using default home path")
            return QDir.homePath()
        return location
    if location_name in (tr('此电脑'), 'This PC', 'My Computer'):
        return 'shell:MyComputerFolder'
    if location_name in (tr('网络'), 'Network'):
        return 'shell:NetworkPlacesFolder'
    if location_name in (tr('回收站'), 'Recycle Bin'):
        return 'shell:RecycleBinFolder'
    if location_name in (tr('用户帐户'), 'User Accounts', tr('程序和功能'), 'Programs and Features',
                         tr('系统'), 'System', tr('设备管理器'), 'Device Manager',
                         tr('网络和共享中心'), 'Network and Sharing Center'):
        return 'shell:ControlPanelFolder'
    return QDir.homePath()


def _path_is_slow_for_shell(path):
    """UNC / OneDrive / 映射网络盘上同步 Shell 调用可能阻塞 UI 线程。"""
    return is_slow_path(path)


def _shell_file_operation_window_open():
    """本进程是否有 Shell 复制/移动/删除进度窗口；此时重建 Shell 视图可能打断正在进行的文件操作。"""
    user32 = ctypes.windll.user32
    pid = os.getpid()
    found = []

    @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.wintypes.HWND, ctypes.wintypes.LPARAM)
    def _check(hwnd, _lparam):
        owner = ctypes.wintypes.DWORD()
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(owner))
        if owner.value == pid:
            name = ctypes.create_unicode_buffer(64)
            user32.GetClassNameW(hwnd, name, 64)
            if name.value == 'OperationStatusWindow':
                found.append(hwnd)
                return False
        return True

    try:
        user32.EnumWindows(_check, 0)
    except OSError:
        return False
    return bool(found)


# ── IExplorerBrowser 键盘消息过滤器 ──────────────────────────────────────────
# Qt 的事件循环会把所有 WM_KEYDOWN/WM_KEYUP/WM_CHAR 消息转换成 QKeyEvent。
# 但 IExplorerBrowser 的子窗口（SHELLDLL_DefView / SysListView32）是纯 Win32 控件，
# 它们依赖直接收到 WM_KEYDOWN 来实现 Delete/Ctrl+C/V/X/F2 等功能。
# QAbstractNativeEventFilter 安装在 QApplication 层，能拦截线程中所有 HWND 的消息。
# 我们在此检测键盘消息是否发往 IExplorerBrowser 子窗口，如果是则手动 Dispatch，
# 返回 True 告诉 Qt 跳过后续处理。

class _IEBKeyboardFilter(QAbstractNativeEventFilter):
    """Application-level native event filter that forwards keyboard messages
    to IExplorerBrowser child windows so that Delete, Ctrl+C/V/X, F2, etc. work."""

    # TabEx 自有快捷键 (ctrl, alt, vk)；随设置更新
    _tabex_hotkeys = _hotkey_reserved_combos({})

    def __init__(self):
        super().__init__()
        self._main_window = None
        self._ieb_hwnds = set()  # 缓存 IExplorerBrowserWidget 的顶层 HWND
        self._ieb_widgets = {}   # HWND → IExplorerBrowserWidget 实例映射
        self._delete_probe_timer = None
        self._debug_first_key = True  # 首次键盘消息诊断
        self._debug_first_call = True  # 首次调用诊断

    def _start_delete_probe(self, widget):
        if _debuglog._diagnostics is None:
            return
        if self._delete_probe_timer is not None:
            try:
                self._delete_probe_timer.stop()
                self._delete_probe_timer.deleteLater()
            except RuntimeError:
                pass
        window = widget.window()
        timer = QTimer(window)
        self._delete_probe_timer = timer
        started = time.monotonic()

        def sample():
            from PyQt5.QtWidgets import QApplication
            elapsed = time.monotonic() - started
            try:
                is_enabled = ctypes.windll.user32.IsWindowEnabled
                is_enabled.argtypes = [ctypes.wintypes.HWND]
                is_enabled.restype = ctypes.wintypes.BOOL
                _debuglog._diagnostic_event(
                    'shell_delete_probe',
                    f'elapsed_seconds={elapsed:.1f} qt_window_enabled={window.isEnabled()} '
                    f'native_window_enabled={bool(is_enabled(int(window.winId())))} '
                    f'qt_modal={QApplication.activeModalWidget() is not None} '
                    f'operation_window_in_process={_shell_file_operation_window_open()}')
            except (OSError, RuntimeError) as error:
                _debuglog._diagnostic_event('shell_delete_probe_failed', type(error).__name__)
            if elapsed >= 300:
                timer.stop()
                timer.deleteLater()
                if self._delete_probe_timer is timer:
                    self._delete_probe_timer = None

        timer.setInterval(5000)
        timer.timeout.connect(sample)
        timer.start()

    def set_main_window(self, mw):
        self._main_window = mw

    def set_tabex_hotkeys(self, combos):
        self._tabex_hotkeys = frozenset(combos)

    def register_ieb_hwnd(self, hwnd, widget=None):
        """注册 IExplorerBrowserWidget 的 winId，用于快速判断子窗口归属"""
        if hwnd:
            self._ieb_hwnds.add(hwnd)
            if widget is not None:
                self._ieb_widgets[hwnd] = widget
            debug_print(f"[IEB KeyFilter] Registered HWND: 0x{hwnd:X}, total: {len(self._ieb_hwnds)}")

    def unregister_ieb_hwnd(self, hwnd):
        self._ieb_hwnds.discard(hwnd)
        self._ieb_widgets.pop(hwnd, None)

    def _find_owner_widget(self, hwnd):
        """从目标 HWND 向上遍历找到拥有它的 IExplorerBrowserWidget"""
        import ctypes
        _GetParent = ctypes.windll.user32.GetParent
        _GetParent.restype = ctypes.wintypes.HWND
        h = hwnd
        for _ in range(30):
            if h in self._ieb_widgets:
                return self._ieb_widgets[h]
            h = _GetParent(h)
            if not h:
                break
        return None

    def _is_ieb_descendant(self, hwnd):
        """判断 hwnd 是否是已注册的某个 IExplorerBrowserWidget 的后代窗口"""
        import ctypes
        _GetParent = ctypes.windll.user32.GetParent
        _GetParent.restype = ctypes.wintypes.HWND  # 确保 64 位 HWND 不被截断
        h = hwnd
        for _ in range(30):
            if h in self._ieb_hwnds:
                return True
            h = _GetParent(h)
            if not h:
                break
        return False

    # 自定义 MSG 结构体，避免依赖 wintypes.MSG 的字段名
    class _MSG(ctypes.Structure):
        _fields_ = [
            ("hwnd", ctypes.c_void_p),
            ("message", ctypes.c_uint),
            ("wParam", ctypes.c_size_t),   # WPARAM = UINT_PTR
            ("lParam", ctypes.c_ssize_t),  # LPARAM = LONG_PTR
            ("time", ctypes.c_uint),
            ("pt_x", ctypes.c_long),
            ("pt_y", ctypes.c_long),
        ]

    def nativeEventFilter(self, eventType, message):
        try:
            # 首次调用诊断 — 确认过滤器被 Qt 调用
            if self._debug_first_call:
                self._debug_first_call = False
                debug_print(f"[IEB KeyFilter] Filter active! eventType={eventType} "
                            f"ieb_hwnds={[hex(h) for h in self._ieb_hwnds]}")

            if eventType not in (b"windows_generic_MSG", b"windows_dispatcher_MSG"):
                return False, 0
            if not self._ieb_hwnds:
                return False, 0

            import ctypes
            from ctypes import cast, POINTER
            msg = cast(int(message), POINTER(self._MSG)).contents

            # 只处理键盘类消息
            if msg.message not in (0x0100, 0x0101, 0x0102, 0x0104, 0x0105, 0x0106):
                return False, 0

            # 首次键盘消息诊断
            if self._debug_first_key and msg.message == 0x0100:
                self._debug_first_key = False
                debug_print(f"[IEB KeyFilter] First WM_KEYDOWN: VK=0x{msg.wParam & 0xFF:02X} "
                            f"target_hwnd=0x{msg.hwnd or 0:X} "
                            f"registered={[hex(h) for h in self._ieb_hwnds]} "
                            f"is_descendant={self._is_ieb_descendant(msg.hwnd) if msg.hwnd else False}")

            # msg.hwnd 是消息的目标窗口；检查它是否属于 IExplorerBrowser
            target_hwnd = msg.hwnd
            if not target_hwnd or not self._is_ieb_descendant(target_hwnd):
                return False, 0

            # 对 WM_KEYDOWN / WM_SYSKEYDOWN，排除 TabEx 自有快捷键
            if msg.message in (0x0100, 0x0104):
                vk = msg.wParam & 0xFF
                ctrl = (ctypes.windll.user32.GetKeyState(0x11) & 0x8000) != 0
                alt  = (ctypes.windll.user32.GetKeyState(0x12) & 0x8000) != 0
                if (ctrl, alt, vk) in self._tabex_hotkeys:
                    return False, 0  # 留给 TabEx 快捷键

            # 通过 IShellView::TranslateAccelerator 转发键盘消息
            # 这是 Shell 控件处理 Ctrl+C/V/X, Delete, F2 等的正确 COM 方式
            widget = self._find_owner_widget(target_hwnd)
            is_delete = msg.message == 0x0100 and (msg.wParam & 0xFF) == 0x2E
            if is_delete and not ctrl and not alt and widget and hasattr(widget, 'parentWidget'):
                shift = (ctypes.windll.user32.GetKeyState(0x10) & 0x8000) != 0
                from .preview import file_view_has_focus
                tab = widget.parentWidget()
                if (not shift and file_view_has_focus()
                        and tab is not None and hasattr(tab, 'recycle_selected_from_shell')
                        and tab.recycle_selected_from_shell()):
                    _debuglog._diagnostic_event('shell_delete_redirect', 'source=keyboard')
                    return True, 0
            started = time.monotonic() if is_delete else None
            stage = 'translate'
            if is_delete:
                _debuglog._diagnostic_event('shell_delete_start', 'source=keyboard')
                if widget:
                    try:
                        self._start_delete_probe(widget)
                    except (OSError, RuntimeError) as error:
                        _debuglog._diagnostic_event('shell_delete_probe_failed', type(error).__name__)
            try:
                if widget and getattr(widget, '_browser', None):
                    if translate_ieb_accelerator(widget._browser, msg):
                        stage = 'translated'
                        return True, 0

                # 回退：直接 Dispatch（处理 TranslateAccelerator 不支持的按键）
                stage = 'dispatch'
                ctypes.windll.user32.TranslateMessage(ctypes.byref(msg))
                ctypes.windll.user32.DispatchMessageW(ctypes.byref(msg))
                stage = 'dispatched'
                return True, 0
            finally:
                if is_delete:
                    _debuglog._diagnostic_event(
                        'shell_delete_return',
                        f'stage={stage} elapsed_seconds={time.monotonic() - started:.3f}')

        except Exception as e:
            debug_print(f"[IEB KeyFilter] Exception: {e}")
            return False, 0


# 全局单例（在 main() 中安装）
_ieb_keyboard_filter = _IEBKeyboardFilter()


def _delete_quietly(widget):
    try:
        widget.deleteLater()
    except RuntimeError:
        pass


class _GrayTint(QWidget):
    """主题色调用的点击穿透半透明层：原生视图底色固定（深色 #191919、浅色白），叠色后接近主题底色。

    例如灰色主题叠 17% 白后约为 #404040。"""

    def __init__(self, owner):
        super().__init__(owner, Qt.Tool | Qt.FramelessWindowHint | Qt.WindowTransparentForInput
                         | Qt.WindowDoesNotAcceptFocus)
        self.setAttribute(Qt.WA_TranslucentBackground, True)
        self.setAttribute(Qt.WA_ShowWithoutActivating, True)
        self.setAttribute(Qt.WA_TransparentForMouseEvents, True)
        self._color = QColor(255, 255, 255, 43)

    def set_color(self, color):
        if color != self._color:
            self._color = QColor(color)
            self.update()

    def paintEvent(self, _event):
        painter = QPainter(self)
        painter.fillRect(self.rect(), self._color)


class IExplorerBrowserWidget(QWidget):
    """
    Qt widget that hosts IExplorerBrowser – the real Windows Explorer shell
    component. Overlay icons depend on Windows Shell and installed extensions.

    Provides a drop-in subset of the QAxWidget API used by FileExplorerTab:
      dynamicCall('Navigate[2](...)', url)  – navigate to a URL or path
      dynamicCall('Refresh()')              – refresh current view
      property('LocationURL')               – current location as file:/// URL
      NavigateComplete2 signal              – emitted on navigation complete
      querySubObject(name)                  – returns None (graceful degradation)
      clear()                               – destroy COM resources
    """
    # (pDisp, url) – matches QAxWidget's NavigateComplete2 signature
    NavigateComplete2 = pyqtSignal(object, object)

    # 异步导航（慢盘）状态信号：宿主标签据此显示 loading / 解除导航锁
    navigationStarted  = pyqtSignal(str)        # path — 后台 PIDL 解析已开始
    navigationFinished = pyqtSignal(str, bool)  # path, ok — 解析失败/无法访问时触发
    navigationFailed   = pyqtSignal(str, int)   # path, HRESULT（0 表示 Shell 报告失败但无错误码）

    # IExplorerBrowser option flags  (SDK shobjidl_core.h values)
    _EBO_SHOWFRAMES  = 0x00000002  # 显示左侧导航窗格
    _EBO_NOTRAVELLOG = 0x00000008  # 禁用前进/后退历史（避免与 TabEx 自身历史冲突）
    _EBO_NOBORDER    = 0x00000040  # 隐藏导航工具栏（地址栏）

    def __init__(self, parent=None):
        super().__init__(parent)
        self._browser      = None
        self._cookie       = ctypes.c_ulong(0)
        self._nav_sink     = None
        self._pane_site    = None
        self._location_url = ''
        self._pending_path = None
        self._warmup_path = None
        self._warmup_refresh_path = None
        self._init_ok      = False
        self._has_view     = False  # 当前 Shell 视图是否成功显示过某个位置
        self._applied_rect_size = None
        # 异步导航（慢盘）：导航代号用于作废过期的后台解析结果；线程引用防 GC
        self._nav_generation = 0
        self._nav_resolver   = None
        self._resolving_generation = None
        self._pending_nav_timer = QTimer(self)
        self._pending_nav_timer.setSingleShot(True)
        self._pending_nav_timer.timeout.connect(self._initialize_pending_browser)
        self._sleep_state = None
        self._restore_timer = QTimer(self)
        self._restore_timer.setSingleShot(True)
        self._restore_timer.timeout.connect(self._restore_sleep_state)
        self._git_overlay = GitOverlayCoordinator(self)
        # Force native HWND creation; IExplorerBrowser::Initialize needs a real HWND
        self.setAttribute(Qt.WA_NativeWindow, True)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)

    # ── QAxWidget compatibility ───────────────────────────────────────────────

    def property(self, name):  # noqa: A003
        """Override QObject.property to expose LocationURL."""
        if name == 'LocationURL':
            return self._location_url
        return super().property(name)

    def dynamicCall(self, sig, *args):
        """QAxWidget-compatible dispatch for Navigate / Refresh calls."""
        s = sig.lower()
        # Match only actual Navigate/Navigate2 calls, skip event signatures
        # (NavigateComplete2, BeforeNavigate2, etc.)
        if (s.startswith('navigate') or s.startswith('navigate2')) and \
           'complete' not in s and 'before' not in s:
            url = str(args[0]) if args else ''
            if url and url != 'None':
                self._navigate_url(url)
        elif 'refresh()' in s:
            self._do_refresh()
        # All other calls (Visible, ToolBar, Silent, NavigateComplete2 events…) are silently ignored

    def querySubObject(self, _name, *_args):
        """Returns None; selection info is not yet available via IExplorerBrowser."""
        return None

    def clear(self):
        """QAxWidget compat: release COM resources."""
        self.cleanup()

    # ── Navigation helpers ────────────────────────────────────────────────────

    def _navigate_url(self, url):
        path = self._url_to_path(url)
        if path:
            self._navigate(path)

    @staticmethod
    def _url_to_path(url):
        if not url:
            return ''
        url = str(url)
        if url.lower().startswith('file:'):
            return _file_url_to_path(url)
        return url  # local path or shell: path – pass through

    def _navigate(self, path):
        if not _COMTYPES_AVAILABLE:
            return
        self._warmup_refresh_path = None
        if hasattr(self, '_git_overlay'):
            self._git_overlay.cancel()
        self._nav_generation += 1
        self._resolving_generation = None
        if not self.isVisible():
            self._pending_path = path
            return
        if not self._init_ok:
            self._pending_path = path
            self._pending_nav_timer.start(25)
            return
        if not self._ensure_browser():
            self._pending_path = path
            return
        self._pending_path = None
        # 慢盘（网络/UNC/OneDrive/映射远程盘）：把阻塞的 PIDL 解析放到后台线程，避免冻结
        # UI 事件循环——一个慢标签不再拖垮其它标签/窗口。本地快盘保持同步（无线程开销）。
        if _path_is_slow_for_shell(path):
            self._navigate_async(path)
        else:
            self._navigate_sync(path)

    def _navigate_sync(self, path):
        """同步导航（本地快盘）：UI 线程内解析 PIDL 并浏览。"""
        # 作废在途的慢盘解析，避免其结果稍后把视图拉回旧目标或误报失败
        self._nav_generation += 1
        self._resolving_generation = None
        try:
            _spdn = ctypes.windll.shell32.SHParseDisplayName
            _spdn.restype  = ctypes.c_long   # HRESULT
            _spdn.argtypes = [
                ctypes.c_wchar_p,
                ctypes.c_void_p,
                ctypes.POINTER(ctypes.c_void_p),
                ctypes.c_ulong,
                ctypes.POINTER(ctypes.c_ulong),
            ]
            pidl  = ctypes.c_void_p(0)
            sfgao = ctypes.c_ulong(0)
            started = time.monotonic()
            hr    = _spdn(path, None, ctypes.byref(pidl), 0, ctypes.byref(sfgao))
            debug_print(f"[Performance] SHParseDisplayName took {(time.monotonic() - started) * 1000:.0f}ms")
            if hr == 0 and pidl.value:
                try:
                    browse_ieb_pidl(self._browser, pidl)
                finally:
                    ctypes.windll.ole32.CoTaskMemFree(pidl)
            else:
                debug_print(f"[IExplorerBrowser] SHParseDisplayName failed "
                            f"hr=0x{hr & 0xFFFFFFFF:08x} for '{path}'")
                self.navigationFailed.emit(path, int(hr))
        except Exception as e:
            debug_print(f"[IExplorerBrowser] _navigate error: {e}")

    def _navigate_async(self, path):
        """异步导航（慢盘）：后台线程解析 PIDL，解析完再由 UI 线程浏览。"""
        # 递增导航代号：解析期间若再次发起导航，旧线程的结果会被作废，避免错误落地
        self._nav_generation += 1
        gen = self._nav_generation
        self._resolving_generation = gen
        try:
            self.navigationStarted.emit(path)
        except Exception:
            pass
        resolver = _PidlResolver(path, gen, self)
        resolver.resolved.connect(self._on_pidl_resolved)
        self._nav_resolver = resolver
        resolver.start()
        _retain_thread_until_finished(resolver)

    def _on_pidl_resolved(self, path, pidl_val, hr, generation):
        """后台 PIDL 解析完成（UI 线程）：作废过期结果，否则浏览到该 PIDL。"""
        # 期间又发起了新导航 → 丢弃过期结果并释放其 PIDL
        if generation != self._nav_generation:
            if pidl_val:
                try:
                    ctypes.windll.ole32.CoTaskMemFree(ctypes.c_void_p(pidl_val))
                except Exception:
                    pass
            return
        self._resolving_generation = None
        try:
            if pidl_val and self._browser is not None:
                pidl = ctypes.c_void_p(pidl_val)
                try:
                    browse_ieb_pidl(self._browser, pidl)
                finally:
                    ctypes.windll.ole32.CoTaskMemFree(pidl)
                # 浏览已发起；内容加载完成由 NavigateComplete2 通知宿主标签隐藏 loading
            else:
                debug_print(f"[IExplorerBrowser] async SHParseDisplayName failed "
                            f"hr=0x{hr & 0xFFFFFFFF:08x} for '{path}'")
                # 解析失败（网络不可达/路径无效）：NavigateComplete2 不会触发，主动通知结束
                if pidl_val:
                    try:
                        ctypes.windll.ole32.CoTaskMemFree(ctypes.c_void_p(pidl_val))
                    except Exception:
                        pass
                try:
                    self.navigationFinished.emit(path, False)
                    self.navigationFailed.emit(path, int(hr))
                except Exception:
                    pass
        except Exception as e:
            debug_print(f"[IExplorerBrowser] async _navigate error: {e}")
            try:
                self.navigationFinished.emit(path, False)
                code = getattr(e, 'hresult', None) or hr or -2147467259  # E_FAIL
                self.navigationFailed.emit(path, int(code))
            except Exception:
                pass

    def _do_refresh(self):
        if self._resolving_generation == self._nav_generation:
            return  # 慢盘导航仍在解析：刷新旧视图会作废该导航
        # 优先原地 IShellView::Refresh（同 Explorer F5）：保留选中项、滚动位置与视图模式，
        # 且不重建 DefView；无视图或失败时才回退为重新导航。
        if self._has_view and self._refresh_shell_view():
            return
        if self._location_url:
            self._navigate_url(self._location_url)

    # ── IExplorerBrowser lifecycle ────────────────────────────────────────────

    def _ensure_browser(self):
        """Create/initialize IExplorerBrowser on first use."""
        if self._init_ok:
            return True
        if not _COMTYPES_AVAILABLE:
            return False
        try:
            hwnd = int(self.winId())
            if not hwnd:
                return False
            browser = comtypes.client.CreateObject(
                _CLSID_ExplorerBrowser,
                interface=_IExplorerBrowser,
            )
            rc = self._native_client_rect(hwnd)
            if rc.right <= rc.left or rc.bottom <= rc.top:
                debug_print(f"[IExplorerBrowser] Empty host client rect: {rc.right}x{rc.bottom}")
                return False
            # 站点须在 Initialize 之前设置，浏览器创建框架时才会询问窗格可见性
            pane_site = _PaneVisibilitySite()
            try:
                browser.QueryInterface(_IObjectWithSite).SetSite(pane_site)
            except Exception as site_error:
                pane_site = None
                debug_print(f"[IExplorerBrowser] SetSite failed: {site_error}")
            fs = _FOLDERSETTINGS(4, 0)  # ViewMode=FVM_DETAILS, fFlags=0
            self._applied_rect_size = None
            browser.Initialize(hwnd, ctypes.byref(rc), ctypes.byref(fs))
            QTimer.singleShot(0, self._sync_browser_rect)
            # EBO_SHOWFRAMES: 显示左侧导航窗格（目录树）
            browser.SetOptions(self._EBO_SHOWFRAMES | self._EBO_NOTRAVELLOG)
            sink   = _NavEventSink(self._on_nav_complete, self._on_nav_failed)
            cookie = browser.Advise(sink)  # out-param returned by comtypes
            self._browser  = browser
            self._pane_site = pane_site
            self._nav_sink = sink
            self._cookie   = ctypes.c_ulong(cookie)
            self._init_ok  = True
            self._has_view = False
            self._created_dark = _theme.is_dark()
            QTimer.singleShot(0, self.update_gray_tint)
            for delay in (150, 800):
                QTimer.singleShot(delay, self._sync_tree_colors)
            _ieb_keyboard_filter.register_ieb_hwnd(hwnd, widget=self)
            debug_print("[IExplorerBrowser] Initialized successfully")
            return True
        except Exception as e:
            debug_print(f"[IExplorerBrowser] Init failed: {e}")
            return False

    def warmup_pending_navigation(self, path):
        """Initialize the hidden browser and navigate this tab's pending local path.

        Args:
            path: Absolute local folder path to warm.

        Returns:
            bool: True if the warm-up navigation was started; otherwise False.
        """
        path = os.path.normpath(path)
        if (self.isVisible() or not os.path.isabs(path) or is_slow_path(path)
                or (self._pending_path is not None
                    and os.path.normcase(os.path.normpath(self._pending_path)) != os.path.normcase(path))):
            return False
        if not self._ensure_browser():
            self._pending_path = path
            return False
        self._pending_path = path
        self._warmup_path = path
        self._warmup_refresh_path = None
        self._navigate_sync(path)
        return True

    def _on_nav_complete(self, path):
        """Called by _NavEventSink when navigation completes."""
        # 已导航到新位置（含用户在视图内双击进入）：更早发起的慢盘解析作废
        self._nav_generation += 1
        self._has_view = True
        norm = os.path.normpath(path)
        if (self._pending_path is not None
                and os.path.normcase(os.path.normpath(self._pending_path)) == os.path.normcase(norm)):
            self._pending_path = None
        warmup_completed = (
            self._warmup_path is not None
            and os.path.normcase(os.path.normpath(self._warmup_path)) == os.path.normcase(norm)
        )
        if warmup_completed:
            self._warmup_path = None
            if not self.isVisible():
                self._warmup_refresh_path = norm
        url  = 'file:///' + quote(norm.replace('\\', '/'), safe='/:')
        self._location_url = url
        generation = self._nav_generation
        self.NavigateComplete2.emit(None, url)
        if getattr(self, '_sleep_state', None):
            if generation == self._nav_generation and self._sleep_state[0] == os.path.normcase(norm):
                self._restore_generation = self._nav_generation
                self._restore_attempts = 8
                self._restore_timer.start(100)
            else:
                self._sleep_state = None
        self._git_overlay.schedule(norm)
        for delay in (150, 900):
            QTimer.singleShot(delay, self._sync_tree_colors)

    def _on_nav_failed(self, path):
        """Shell 报告导航失败（如在已断开的共享中打开子文件夹）。"""
        self._sleep_state = None
        norm = os.path.normpath(path)
        if (self._warmup_path is not None
                and os.path.normcase(os.path.normpath(self._warmup_path)) == os.path.normcase(norm)):
            self._warmup_path = None
            self._pending_path = norm
        self.navigationFailed.emit(norm, 0)

    def _refresh_shell_view(self):
        return refresh_ieb_shell_view(self._browser)

    def _refresh_after_warmup(self):
        """Refresh Shell item state after a hidden warm-up view becomes visible.

        Returns:
            None.
        """
        path = self._warmup_refresh_path
        if path is None or not self.isVisible() or not self._browser or not self._has_view:
            return
        current_path = os.path.normcase(os.path.normpath(self._url_to_path(self._location_url)))
        self._warmup_refresh_path = None
        if current_path != os.path.normcase(os.path.normpath(path)):
            return
        if not self._refresh_shell_view():
            debug_print(f"[IExplorerBrowser] Could not refresh icons after hidden warm-up: {path}")

    # ── 左侧目录树配色校正 ────────────────────────────────────────────────────

    _TREE_DARK_BG = 0x191919
    _TREE_DARK_TEXT = 0xFFFFFF

    def _sync_tree_colors(self):
        """新建的 Shell 视图偶尔不会给左侧目录树（SysTreeView32）应用深色，导致深色/灰色主题下目录树仍是白底；
        发现与当前主题不符时手动补上配色。"""
        if not self._init_ok or not self._browser:
            return
        try:
            user32 = ctypes.windll.user32
            wt = ctypes.wintypes
            enum_proc_type = ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)
            user32.EnumChildWindows.argtypes = [wt.HWND, enum_proc_type, wt.LPARAM]
            user32.GetClassNameW.argtypes = [wt.HWND, wt.LPWSTR, ctypes.c_int]
            user32.SendMessageW.argtypes = [wt.HWND, ctypes.c_uint, wt.WPARAM, wt.LPARAM]
            user32.SendMessageW.restype = ctypes.c_long
            user32.InvalidateRect.argtypes = [wt.HWND, ctypes.c_void_p, wt.BOOL]
            trees = []

            def collect(child_hwnd, _lparam):
                class_name = ctypes.create_unicode_buffer(64)
                user32.GetClassNameW(child_hwnd, class_name, len(class_name))
                if class_name.value == 'SysTreeView32':
                    trees.append(child_hwnd)
                return True

            user32.EnumChildWindows(int(self.winId()), enum_proc_type(collect), 0)
            dark = _theme.is_dark()
            uxtheme = ctypes.windll.uxtheme
            uxtheme.SetWindowTheme.argtypes = [wt.HWND, wt.LPCWSTR, wt.LPCWSTR]
            TVM_SETBKCOLOR, TVM_SETTEXTCOLOR, TVM_GETBKCOLOR = 0x111D, 0x111E, 0x111F
            for tree in trees:
                bg = user32.SendMessageW(tree, TVM_GETBKCOLOR, 0, 0) & 0xFFFFFF
                if dark and bg != self._TREE_DARK_BG:
                    uxtheme.SetWindowTheme(tree, 'DarkMode_Explorer', None)
                    user32.SendMessageW(tree, TVM_SETBKCOLOR, 0, self._TREE_DARK_BG)
                    user32.SendMessageW(tree, TVM_SETTEXTCOLOR, 0, self._TREE_DARK_TEXT)
                elif not dark and bg == self._TREE_DARK_BG:
                    uxtheme.SetWindowTheme(tree, 'Explorer', None)
                    user32.SendMessageW(tree, TVM_SETBKCOLOR, 0, 0xFFFFFF)
                    user32.SendMessageW(tree, TVM_SETTEXTCOLOR, 0, 0x000000)
                else:
                    continue
                user32.InvalidateRect(tree, None, True)
                debug_print(f"[IExplorerBrowser] Corrected navigation tree colors (dark={dark})")
        except Exception:
            dbg_exc("IExplorerBrowser._sync_tree_colors")

    # ── 主题色调：在原生视图上叠加半透明主题色 ──────────────────────────────

    def update_gray_tint(self):
        """原生资源管理器的底色固定且无法改色；灰色、Monokai、Solarized 等主题在其上叠一层点击穿透的
        半透明色，把底色调到与其余界面一致。视图按另一种深浅色创建（如主题预览中）或未显示时隐藏。"""
        window = self.window()
        color = _theme.view_tint()
        wanted = (color is not None and self._init_ok and self.isVisible() and window is not None
                  and not window.isMinimized() and getattr(self, '_created_dark', None) == _theme.is_dark())
        tint = getattr(self, '_gray_tint', None)
        if not wanted:
            if tint is not None:
                tint.hide()
            return
        if tint is None or tint.parentWidget() is not window:
            if tint is not None:
                tint.deleteLater()
            tint = self._gray_tint = _GrayTint(window)
            self.destroyed.connect(lambda _obj=None, t=tint: _delete_quietly(t))
            window.installEventFilter(self)
        tint.set_color(color)
        tint.setGeometry(QRect(self.mapToGlobal(QPoint(0, 0)), self.size()))
        if not tint.isVisible():
            tint.show()

    def eventFilter(self, obj, event):
        if obj is self.window() and event.type() in (
                QEvent.Move, QEvent.Resize, QEvent.WindowStateChange, QEvent.Show, QEvent.Hide):
            QTimer.singleShot(0, self.update_gray_tint)
        return super().eventFilter(obj, event)

    def moveEvent(self, event):
        super().moveEvent(event)
        self.update_gray_tint()

    def hideEvent(self, event):
        super().hideEvent(event)
        self._git_overlay.cancel()
        self.update_gray_tint()

    # ── Qt event overrides ────────────────────────────────────────────────────

    def showEvent(self, event):
        super().showEvent(event)
        QTimer.singleShot(0, self.update_gray_tint)
        QTimer.singleShot(0, self._sync_browser_rect_if_stale)
        QTimer.singleShot(150, self._sync_browser_rect_if_stale)
        if self._pending_path and self._warmup_path is None:
            self._pending_nav_timer.start(25)
        elif self._browser and self._location_url:
            self._git_overlay.schedule(self._url_to_path(self._location_url))
        if self._warmup_refresh_path is not None:
            QTimer.singleShot(200, self._refresh_after_warmup)

    def _initialize_pending_browser(self):
        if not self.isVisible() or not self._pending_path:
            return
        path = self._pending_path
        if not self._init_ok and not self._ensure_browser():
            return
        self._pending_path = None
        self._navigate(path)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._sync_browser_rect()
        QTimer.singleShot(0, self._sync_browser_rect_if_stale)

    def _sync_browser_rect_if_stale(self):
        """Qt 的 resizeEvent 可能先于原生 HWND 尺寸更新（如分屏合并后），
        此时 GetClientRect 仍是旧尺寸；延迟一轮事件循环后按真实客户区重新同步。"""
        if not self._browser:
            return
        try:
            rc = self._native_client_rect(int(self.winId()))
            size = (rc.right - rc.left, rc.bottom - rc.top)
            if size != getattr(self, '_applied_rect_size', None):
                self._sync_browser_rect()
        except Exception:
            pass

    @staticmethod
    def _native_client_rect(hwnd):
        user32 = ctypes.windll.user32
        user32.GetClientRect.argtypes = [
            ctypes.wintypes.HWND,
            ctypes.POINTER(ctypes.wintypes.RECT),
        ]
        user32.GetClientRect.restype = ctypes.wintypes.BOOL
        rect = ctypes.wintypes.RECT()
        if not user32.GetClientRect(hwnd, ctypes.byref(rect)):
            raise ctypes.WinError()
        return rect

    def _sync_browser_rect(self):
        """Keep the native Explorer view fitted to this widget's client area."""
        if self._browser:
            try:
                hwnd = int(self.winId())
                rc = self._native_client_rect(hwnd)
                size = (rc.right - rc.left, rc.bottom - rc.top)
                if size == self._applied_rect_size:
                    return
                hr = self._browser.SetRect(None, rc)
                self._applied_rect_size = size
                debug_print(f"[IEB Geometry] SetRect={hr!r} client={size[0]}x{size[1]}")
            except Exception as e:
                debug_print(f"[IExplorerBrowser] SetRect failed: {e}")

    # ── Cleanup ───────────────────────────────────────────────────────────────

    def cleanup(self):
        self._pending_nav_timer.stop()
        self._restore_timer.stop()
        self._sleep_state = None
        self._git_overlay.cancel()
        # 作废任何在途的后台 PIDL 解析，并断开信号，避免结果回调已销毁的 COM 浏览器
        self._nav_generation += 1
        resolver = getattr(self, '_nav_resolver', None)
        if resolver is not None:
            try:
                resolver.resolved.disconnect()
            except Exception:
                pass
            try:
                if resolver.isRunning():
                    resolver.wait(200)  # SHParseDisplayName 无法中断，短等即可，结果会被作废
            except Exception:
                pass
            self._nav_resolver = None
        if self._browser is None:
            return
        try:
            if self._cookie.value:
                self._browser.Unadvise(self._cookie)
        except Exception:
            dbg_exc("IExplorerBrowser.Unadvise")
        try:
            self._browser.Destroy()
        except Exception:
            dbg_exc("IExplorerBrowser.Destroy")
        if getattr(self, '_pane_site', None) is not None:
            try:
                self._browser.QueryInterface(_IObjectWithSite).SetSite(None)
            except Exception:
                dbg_exc("IExplorerBrowser.SetSite(None)")
            self._pane_site = None
        try:
            hwnd = int(self.winId())
            _ieb_keyboard_filter.unregister_ieb_hwnd(hwnd)
        except Exception:
            dbg_exc("IExplorerBrowser.unregister_hwnd")
        self._browser  = None
        self._nav_sink = None
        self._init_ok  = False
        self._warmup_path = None
        self._warmup_refresh_path = None
        self.update_gray_tint()

    def hibernate(self, path):
        """销毁 Shell 视图以释放资源；下次显示时在 showEvent 中按 path 重建。"""
        if not self._init_ok or not path:
            return False
        state = None
        key = os.path.normcase(os.path.normpath(path))
        if (getattr(self, '_has_view', False) and os.path.isabs(path)
                and os.path.normcase(os.path.normpath(self._url_to_path(self._location_url))) == key):
            state = capture_view_state(self._browser)
        self.cleanup()
        if state is not None:
            self._sleep_state = (key, state)
        self._pending_path = path
        return True

    def _restore_sleep_state(self):
        if not self._sleep_state or self._restore_generation != self._nav_generation:
            self._sleep_state = None
            return
        self._restore_attempts -= 1
        if restore_view_state(self._browser, self._sleep_state[1], waking=True,
                              wait_for_items=self._restore_attempts > 0):
            self._sleep_state = None
        elif self._restore_attempts:
            self._restore_timer.start(150)
        else:
            debug_print('[Hibernate] Folder view did not become ready in time')
            self._sleep_state = None

    def closeEvent(self, event):
        self.cleanup()
        super().closeEvent(event)


def _refresh_gray_tint(widget):
    if isinstance(widget, IExplorerBrowserWidget):
        widget.update_gray_tint()


_theme.add_widget_hook(_refresh_gray_tint)
