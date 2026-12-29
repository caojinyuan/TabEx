"""接管外部资源管理器窗口：监视线程、窗口隐藏与路径读取。

由 MainWindow 继承；从 mainwindow.py 拆出，行为不变。"""

import ctypes.wintypes
import threading
import time

from .debuglog import debug_print
from .i18n import tr
from .shellview import _explorer_location_to_path
from .system import HAS_PYWIN

if HAS_PYWIN:
    import win32con
    import win32gui


class ExplorerMonitorMixin:
    def start_explorer_monitor(self):
        """启动Explorer窗口监听（优化版）"""
        # 检查配置是否启用
        if not self.config.get("enable_explorer_monitor", True):
            debug_print("[Explorer Monitor] Monitoring disabled in config")
            return
        
        if not HAS_PYWIN:
            debug_print("[Explorer Monitor] Windows API not available, monitoring disabled")
            return
        
        # 获取监听间隔配置（默认2秒，更轻量）
        self.monitor_interval = self.config.get("explorer_monitor_interval", 2.0)
        debug_print(f"[Explorer Monitor] Will start monitoring in 3 seconds (interval: {self.monitor_interval}s)...")
        self.explorer_monitoring = False
        self.known_explorer_windows = set()  # 记录已知的Explorer窗口
        self.last_check_time = 0  # 上次检查时间
        
        # 延迟启动监听，确保主窗口完全初始化
        from PyQt5.QtCore import QTimer
        QTimer.singleShot(3000, self._start_monitor_thread)

    def _start_monitor_thread(self):
        """实际启动监听线程（延迟调用）"""
        if self.monitor_thread and self.monitor_thread.is_alive():
            debug_print("[Explorer Monitor] Monitor thread already running")
            return

        try:
            self.monitor_our_window = int(self.winId())  # 记录我们自己的窗口句柄
            self.explorer_monitoring = True
            debug_print("[Explorer Monitor] Starting Explorer window monitoring...")
            
            # 启动监听线程
            monitor_thread = threading.Thread(target=self._explorer_monitor_loop, daemon=True)
            self.monitor_thread = monitor_thread
            monitor_thread.start()
        except Exception as e:
            debug_print(f"[Explorer Monitor] Failed to start: {e}")

    def stop_explorer_monitor(self):
        """停止Explorer窗口监听"""
        self.explorer_monitoring = False
        self.known_explorer_windows.clear()
        debug_print("[Explorer Monitor] Stopped")

    def _explorer_monitor_loop(self):
        """Explorer窗口监听循环：优先响应窗口显示事件，钩子不可用时按间隔轮询。"""
        pythoncom_initialized = False
        show_hook = None
        try:
            try:
                import pythoncom
                pythoncom.CoInitialize()
                pythoncom_initialized = True
            except Exception as e:
                debug_print(f"[Explorer Monitor] COM init failed: {e}")

            # 首先记录所有已存在的Explorer窗口
            def enum_windows_callback(hwnd, _):
                try:
                    class_name = win32gui.GetClassName(hwnd)
                    # CabinetWClass: 标准Explorer窗口
                    # ExploreWClass: 另一种Explorer窗口类型（如通过"打开文件夹"打开的）
                    if class_name in ("CabinetWClass", "ExploreWClass"):
                        if win32gui.IsWindowVisible(hwnd):
                            self.known_explorer_windows.add(hwnd)
                except Exception:
                    pass
                return True
            
            win32gui.EnumWindows(enum_windows_callback, None)
            debug_print(f"[Explorer Monitor] Found {len(self.known_explorer_windows)} existing Explorer windows")
            show_hook = self._create_explorer_show_hook()
            # 事件驱动时仍保留低频全量扫描兜底
            fallback_interval = max(10.0, float(self.monitor_interval)) if show_hook else self.monitor_interval
            debug_print(f"[Explorer Monitor] Mode: {'event-driven' if show_hook else 'polling'}, "
                        f"scan interval: {fallback_interval}s")
            
            while self.explorer_monitoring:
                if show_hook:
                    triggered = self._wait_explorer_show_event(show_hook, fallback_interval)
                    if not self.explorer_monitoring:
                        break
                    if triggered:
                        # 给新窗口一点时间设置标题和位置
                        time.sleep(0.1)
                        show_hook['pending'].clear()
                else:
                    time.sleep(self.monitor_interval)
                    # 防抖：如果距离上次检查太近，跳过
                    if time.time() - self.last_check_time < self.monitor_interval * 0.8:
                        continue
                
                self.last_check_time = time.time()
                current_explorer_windows = set()
                
                def check_windows_callback(hwnd, _):
                    try:
                        class_name = win32gui.GetClassName(hwnd)
                        # CabinetWClass: 标准Explorer窗口
                        # ExploreWClass: 另一种Explorer窗口类型
                        if class_name in ("CabinetWClass", "ExploreWClass"):
                            if win32gui.IsWindowVisible(hwnd):
                                current_explorer_windows.add(hwnd)
                    except Exception:
                        pass
                    return True
                
                win32gui.EnumWindows(check_windows_callback, None)
                
                # 找出新增的窗口
                new_windows = current_explorer_windows - self.known_explorer_windows
                
                # 优化：如果没有新窗口，直接跳过处理
                if not new_windows:
                    self.known_explorer_windows = current_explorer_windows
                    continue
                
                debug_print(f"[Explorer Monitor] Detected {len(new_windows)} new Explorer window(s)")
                
                for hwnd in new_windows:
                    # 检查是否是我们自己的窗口（避免误捕获嵌入的Explorer控件）
                    try:
                        # 获取窗口标题
                        title = win32gui.GetWindowText(hwnd)
                        
                        debug_print(f"[Explorer Monitor] Checking window: {hwnd} - {title}")
                        
                        # 检查窗口标题是否为控制面板或其子项
                        if (title in [tr('控制面板'), 'Control Panel'] or 
                            title.startswith(tr('控制面板\\')) or title.startswith(tr('控制面板 - ')) or 
                            title.startswith('Control Panel\\') or title.startswith('Control Panel - ') or
                            tr('\\控制面板\\') in title):
                            debug_print(f"[Explorer Monitor] Control Panel detected by title, keeping original window")
                            continue
                        
                        # 只排除明确是我们应用的主窗口，不要误排除路径中包含TabEx的Explorer窗口
                        # 只匹配带版本号的程序标题，避免排除名称以 TabEx 开头的文件夹。
                        if title.startswith(("TabEx v", "TabExplorer v")):
                            debug_print(f"[Explorer Monitor] Skipping our main window: {title}")
                            continue
                        
                        # 获取窗口的父窗口，如果父窗口是我们的应用，则跳过
                        try:
                            parent = win32gui.GetParent(hwnd)
                            if parent == self.monitor_our_window:
                                debug_print(f"[Explorer Monitor] Skipping child window")
                                continue
                        except Exception:
                            pass
                        
                        debug_print(f"[Explorer Monitor] New Explorer window detected: {hwnd} - {title}")
                        # 先隐藏外部窗口，避免在读取路径和嵌入期间闪现；不接管时恢复显示
                        hidden = self._set_external_explorer_visible(hwnd, False)
                        handed_off = False
                        try:
                            path = self._get_explorer_path(hwnd)

                            if path:
                                debug_print(f"[Explorer Monitor] ✓ Path: {path}")

                                # 控制面板及其子目录直接在原窗口打开，不拦截
                                if self._is_control_panel_path_for_monitor(path):
                                    debug_print(f"[Explorer Monitor] Control Panel detected, keeping original window")
                                    continue

                                # 非控制面板路径，发送信号并关闭原窗口
                                self.open_path_signal.emit(path)
                                handed_off = True
                                time.sleep(0.2)
                                try:
                                    win32gui.PostMessage(hwnd, win32con.WM_CLOSE, 0, 0)
                                    debug_print(f"[Explorer Monitor] ✓ Closed original Explorer (hwnd={hwnd})")
                                except Exception as e:
                                    debug_print(f"[Explorer Monitor] ✗ Failed to close: {e}")
                            else:
                                debug_print(f"[Explorer Monitor] ✗ Could not get path from {hwnd}")
                        finally:
                            if hidden and not handed_off:
                                self._set_external_explorer_visible(hwnd, True)
                    
                    except Exception as e:
                        debug_print(f"[Explorer Monitor] Error processing window {hwnd}: {e}")
                
                # 更新已知窗口列表
                self.known_explorer_windows = current_explorer_windows
                
        except Exception as e:
            debug_print(f"[Explorer Monitor] Monitor loop error: {e}")
            import traceback
            traceback.print_exc()
        finally:
            if show_hook:
                show_hook['user32'].UnhookWinEvent(show_hook['handle'])
            self.explorer_monitoring = False
            self.known_explorer_windows.clear()
            self.monitor_thread = None
            if pythoncom_initialized:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass

    def _create_explorer_show_hook(self):
        """在监听线程上订阅 EVENT_OBJECT_SHOW，开启 Explorer 顶层窗口时置位 pending。"""
        try:
            wt = ctypes.wintypes
            user32 = ctypes.WinDLL('user32', use_last_error=True)
            proc_type = ctypes.WINFUNCTYPE(None, wt.HANDLE, wt.DWORD, wt.HWND, wt.LONG, wt.LONG, wt.DWORD, wt.DWORD)
            user32.SetWinEventHook.argtypes = (wt.DWORD, wt.DWORD, wt.HMODULE, proc_type, wt.DWORD, wt.DWORD, wt.DWORD)
            user32.SetWinEventHook.restype = wt.HANDLE
            user32.UnhookWinEvent.argtypes = (wt.HANDLE,)
            user32.GetClassNameW.argtypes = (wt.HWND, wt.LPWSTR, ctypes.c_int)
            user32.MsgWaitForMultipleObjects.argtypes = (wt.DWORD, ctypes.c_void_p, wt.BOOL, wt.DWORD, wt.DWORD)
            user32.PeekMessageW.argtypes = (ctypes.POINTER(wt.MSG), wt.HWND, ctypes.c_uint, ctypes.c_uint, ctypes.c_uint)
            pending = threading.Event()
            class_buffer = ctypes.create_unicode_buffer(32)

            def on_show(_hook, _event, hwnd, id_object, id_child, _thread, _time):
                if id_object == 0 and id_child == 0 and hwnd:
                    if user32.GetClassNameW(hwnd, class_buffer, 32) and class_buffer.value in ("CabinetWClass", "ExploreWClass"):
                        pending.set()

            callback = proc_type(on_show)
            # EVENT_OBJECT_SHOW；WINEVENT_OUTOFCONTEXT(0) | WINEVENT_SKIPOWNPROCESS(2)
            handle = user32.SetWinEventHook(0x8002, 0x8002, None, callback, 0, 0, 0x0002)
            if not handle:
                debug_print(f"[Explorer Monitor] SetWinEventHook failed err={ctypes.get_last_error()}")
                return None
            return {'user32': user32, 'handle': handle, 'callback': callback, 'pending': pending}
        except Exception as e:
            debug_print(f"[Explorer Monitor] Show hook unavailable: {e}")
            return None

    def _wait_explorer_show_event(self, show_hook, timeout_s):
        """泵消息等待窗口显示事件；返回 True 表示有新 Explorer 窗口。"""
        user32 = show_hook['user32']
        pending = show_hook['pending']
        msg = ctypes.wintypes.MSG()
        deadline = time.monotonic() + timeout_s
        while self.explorer_monitoring and not pending.is_set():
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                return False
            # QS_ALLINPUT；分片等待以便及时响应停止请求
            user32.MsgWaitForMultipleObjects(0, None, False, int(min(remaining, 0.25) * 1000), 0x04FF)
            while user32.PeekMessageW(ctypes.byref(msg), None, 0, 0, 1):
                user32.TranslateMessage(ctypes.byref(msg))
                user32.DispatchMessageW(ctypes.byref(msg))
        return pending.is_set()

    @staticmethod
    def _set_external_explorer_visible(hwnd, visible):
        try:
            win32gui.ShowWindow(hwnd, win32con.SW_SHOW if visible else win32con.SW_HIDE)
            return True
        except Exception as e:
            debug_print(f"[Explorer Monitor] ShowWindow({visible}) failed for {hwnd}: {e}")
            return False

    def _get_explorer_path(self, hwnd):
        """通过COM接口获取Explorer窗口的当前路径"""
        try:
            # 使用Shell.Application COM对象
            import win32com.client
            
            # 多次尝试获取路径（有时窗口刚打开时COM对象还没准备好）
            for attempt in range(3):
                try:
                    shell = win32com.client.Dispatch("Shell.Application")
                    
                    # 遍历所有打开的Explorer窗口
                    for window in shell.Windows():
                        try:
                            # 获取窗口句柄
                            window_hwnd = window.HWND
                            
                            if window_hwnd == hwnd:
                                # 先尝试获取 LocationName，用于识别控制面板
                                location_name = None
                                try:
                                    location_name = window.LocationName
                                    debug_print(f"[Explorer Monitor] LocationName: {location_name}")
                                except Exception:
                                    pass
                                
                                # 获取当前路径
                                location = window.LocationURL
                                
                                debug_print(f"[Explorer Monitor] LocationURL: {location}")
                                return _explorer_location_to_path(location, location_name)
                        except Exception as e:
                            debug_print(f"[Explorer Monitor] Error accessing window properties: {e}")
                            continue
                    
                    # 如果第一次没找到，等待一下再试
                    if attempt < 2:
                        time.sleep(0.2)
                        
                except Exception as e:
                    debug_print(f"[Explorer Monitor] Attempt {attempt + 1} failed: {e}")
                    if attempt < 2:
                        time.sleep(0.2)
            
            return None
            
        except Exception as e:
            debug_print(f"[Explorer Monitor] Error getting path: {e}")
            import traceback
            traceback.print_exc()
            return None
