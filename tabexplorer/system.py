"""进程资源信息、外部程序启动与后台线程保留。"""

import os
import subprocess
import threading
import time

from .i18n import tr
from .constants import SUPPORTED_TERMINAL_TOOLS, TITLE_SHORTCUT_EXTENSIONS
from .debuglog import debug_print


def detect_notepad_plus_plus():
    """检测系统中是否安装了 Notepad++。"""
    import shutil

    exe_path = shutil.which('notepad++.exe')
    if exe_path:
        return exe_path

    common_paths = [
        r'C:\Program Files\Notepad++\notepad++.exe',
        r'C:\Program Files (x86)\Notepad++\notepad++.exe',
        os.path.expandvars(r'%PROGRAMFILES%\Notepad++\notepad++.exe'),
        os.path.expandvars(r'%PROGRAMFILES(X86)%\Notepad++\notepad++.exe'),
        os.path.expandvars(r'%LOCALAPPDATA%\Programs\Notepad++\notepad++.exe'),
    ]
    for path in common_paths:
        if os.path.exists(path):
            return path
    return None


def format_file_size(size_bytes):
    """将字节数格式化为带单位的人类可读字符串。"""
    if size_bytes < 1024:
        return f"{size_bytes} B"
    if size_bytes < 1024 * 1024:
        return f"{size_bytes / 1024:.1f} KB"
    if size_bytes < 1024 * 1024 * 1024:
        return f"{size_bytes / (1024 * 1024):.1f} MB"
    return f"{size_bytes / (1024 * 1024 * 1024):.1f} GB"


def _init_win_process_api():
    """进程信息相关 Win32 结构与函数只定义一次：函数内定义 ctypes 结构并调用 POINTER()
    会在 ctypes 全局指针类型缓存中永久留下新类，周期调用时持续泄漏。"""
    if os.name != 'nt':
        return None
    import ctypes
    import types
    from ctypes import wintypes

    class PROCESS_MEMORY_COUNTERS_EX(ctypes.Structure):
        _fields_ = [
            ('cb', wintypes.DWORD), ('PageFaultCount', wintypes.DWORD),
            ('PeakWorkingSetSize', ctypes.c_size_t), ('WorkingSetSize', ctypes.c_size_t),
            ('QuotaPeakPagedPoolUsage', ctypes.c_size_t), ('QuotaPagedPoolUsage', ctypes.c_size_t),
            ('QuotaPeakNonPagedPoolUsage', ctypes.c_size_t), ('QuotaNonPagedPoolUsage', ctypes.c_size_t),
            ('PagefileUsage', ctypes.c_size_t), ('PeakPagefileUsage', ctypes.c_size_t),
            ('PrivateUsage', ctypes.c_size_t),
        ]

    class FILETIME(ctypes.Structure):
        _fields_ = [('dwLowDateTime', wintypes.DWORD), ('dwHighDateTime', wintypes.DWORD)]

    class PROCESSENTRY32W(ctypes.Structure):
        _fields_ = [
            ('dwSize', wintypes.DWORD),
            ('cntUsage', wintypes.DWORD),
            ('th32ProcessID', wintypes.DWORD),
            ('th32DefaultHeapID', ctypes.c_size_t),
            ('th32ModuleID', wintypes.DWORD),
            ('cntThreads', wintypes.DWORD),
            ('th32ParentProcessID', wintypes.DWORD),
            ('pcPriClassBase', ctypes.c_long),
            ('dwFlags', wintypes.DWORD),
            ('szExeFile', ctypes.c_wchar * 260),
        ]

    kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
    psapi = ctypes.WinDLL('psapi', use_last_error=True)
    user32 = ctypes.WinDLL('user32', use_last_error=True)
    kernel32.GetCurrentProcess.restype = wintypes.HANDLE
    kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
    kernel32.OpenProcess.restype = wintypes.HANDLE
    kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
    kernel32.GetProcessHandleCount.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.DWORD)]
    kernel32.CreateToolhelp32Snapshot.argtypes = [wintypes.DWORD, wintypes.DWORD]
    kernel32.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
    pe_ptr = ctypes.POINTER(PROCESSENTRY32W)
    kernel32.Process32FirstW.argtypes = [wintypes.HANDLE, pe_ptr]
    kernel32.Process32FirstW.restype = wintypes.BOOL
    kernel32.Process32NextW.argtypes = [wintypes.HANDLE, pe_ptr]
    kernel32.Process32NextW.restype = wintypes.BOOL
    filetime_ptr = ctypes.POINTER(FILETIME)
    kernel32.GetProcessTimes.argtypes = [wintypes.HANDLE, filetime_ptr, filetime_ptr, filetime_ptr, filetime_ptr]
    kernel32.GetProcessTimes.restype = wintypes.BOOL
    psapi.GetProcessMemoryInfo.argtypes = [
        wintypes.HANDLE, ctypes.POINTER(PROCESS_MEMORY_COUNTERS_EX), wintypes.DWORD]
    psapi.GetProcessMemoryInfo.restype = wintypes.BOOL
    user32.GetGuiResources.argtypes = [wintypes.HANDLE, wintypes.DWORD]
    user32.GetGuiResources.restype = wintypes.DWORD
    return types.SimpleNamespace(ctypes=ctypes, wintypes=wintypes, kernel32=kernel32, psapi=psapi,
                                 user32=user32, Counters=PROCESS_MEMORY_COUNTERS_EX, FILETIME=FILETIME,
                                 ProcessEntry=PROCESSENTRY32W)


try:
    _WIN_PROCESS_API = _init_win_process_api()
except Exception:
    _WIN_PROCESS_API = None


def _process_counters(target):
    api = _WIN_PROCESS_API
    counters = api.Counters()
    counters.cb = api.ctypes.sizeof(counters)
    if not api.psapi.GetProcessMemoryInfo(target, api.ctypes.byref(counters), counters.cb):
        return None
    return counters


def get_process_memory_usage_mb():
    """Return current process working set in MB on Windows, else None."""
    if _WIN_PROCESS_API is None:
        return None
    try:
        counters = _process_counters(_WIN_PROCESS_API.kernel32.GetCurrentProcess())
        if counters is not None:
            return round(float(counters.WorkingSetSize) / (1024 * 1024), 2)
    except Exception:
        return None
    return None


def get_process_resources(pid=None):
    """返回进程的私有提交内存(MB)、句柄数、GDI 与 USER 对象数；pid 缺省为当前进程，失败返回 None。

    工作集会被系统裁剪，无法反映真实占用；私有提交内存、句柄和 GDI/USER 对象才是判断泄漏的依据。"""
    api = _WIN_PROCESS_API
    if api is None:
        return None
    handle = None
    try:
        if pid is None:
            target = api.kernel32.GetCurrentProcess()
        else:
            # PROCESS_QUERY_INFORMATION | PROCESS_QUERY_LIMITED_INFORMATION
            target = handle = api.kernel32.OpenProcess(0x0400 | 0x1000, False, int(pid))
            if not target:
                return None
        counters = _process_counters(target)
        if counters is None:
            return None
        handles = api.wintypes.DWORD(0)
        api.kernel32.GetProcessHandleCount(target, api.ctypes.byref(handles))
        return {
            'commit_mb': round(float(counters.PrivateUsage) / (1024 * 1024), 2),
            'handles': int(handles.value),
            'gdi_objects': int(api.user32.GetGuiResources(target, 0)),
            'user_objects': int(api.user32.GetGuiResources(target, 1)),
        }
    except Exception:
        return None
    finally:
        if handle:
            api.kernel32.CloseHandle(handle)


# CPU 占用率采样状态（进程 CPU 时间 / 挂钟时间 增量法，无 psutil 依赖）
_cpu_last_proc_time = None
_cpu_last_wall_time = None
_cpu_logical_count = os.cpu_count() or 1


def get_process_cpu_percent():
    """返回本进程自上次调用以来的平均 CPU 占用率（0~100，按逻辑核归一）。
    Windows 用 GetProcessTimes 取内核+用户时间增量除以挂钟增量；非 Windows 返回 None。"""
    global _cpu_last_proc_time, _cpu_last_wall_time
    if _WIN_PROCESS_API is None:
        return None
    try:
        api = _WIN_PROCESS_API
        FILETIME, ctypes = api.FILETIME, api.ctypes
        kernel32 = api.kernel32
        creation = FILETIME(); exitt = FILETIME(); kern = FILETIME(); user = FILETIME()
        if not kernel32.GetProcessTimes(kernel32.GetCurrentProcess(),
                                        ctypes.byref(creation), ctypes.byref(exitt),
                                        ctypes.byref(kern), ctypes.byref(user)):
            return None
        proc_100ns = ((kern.dwHighDateTime << 32) | kern.dwLowDateTime) + \
                     ((user.dwHighDateTime << 32) | user.dwLowDateTime)
        now = time.monotonic()
        if _cpu_last_proc_time is None:
            _cpu_last_proc_time = proc_100ns
            _cpu_last_wall_time = now
            return None
        wall_delta = now - _cpu_last_wall_time
        proc_delta = (proc_100ns - _cpu_last_proc_time) / 1e7  # 100ns -> seconds
        _cpu_last_proc_time = proc_100ns
        _cpu_last_wall_time = now
        if wall_delta <= 0:
            return None
        pct = (proc_delta / wall_delta) * 100.0 / _cpu_logical_count
        return max(0.0, min(100.0, pct))
    except Exception:
        return None


# 整机 CPU 采样状态（GetSystemTimes：idle/kernel/user 时间增量，1 - idle/total = 占用率）
_sys_cpu_last_idle = None
_sys_cpu_last_total = None


def get_system_cpu_percent():
    """返回整机 CPU 占用率（0~100）。Windows 用 GetSystemTimes 计算 idle/total 增量；
    非 Windows 返回 None。需间隔调用两次取增量。"""
    global _sys_cpu_last_idle, _sys_cpu_last_total
    if os.name != 'nt':
        return None
    try:
        import ctypes
        from ctypes import wintypes

        class FILETIME(ctypes.Structure):
            _fields_ = [('dwLowDateTime', wintypes.DWORD), ('dwHighDateTime', wintypes.DWORD)]

        kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
        idle = FILETIME(); kern = FILETIME(); user = FILETIME()
        if not kernel32.GetSystemTimes(ctypes.byref(idle), ctypes.byref(kern), ctypes.byref(user)):
            return None
        idle_t = (idle.dwHighDateTime << 32) | idle.dwLowDateTime
        kern_t = (kern.dwHighDateTime << 32) | kern.dwLowDateTime  # 含 idle
        user_t = (user.dwHighDateTime << 32) | user.dwLowDateTime
        total = kern_t + user_t
        if _sys_cpu_last_total is None:
            _sys_cpu_last_idle = idle_t
            _sys_cpu_last_total = total
            return None
        idle_d = idle_t - _sys_cpu_last_idle
        total_d = total - _sys_cpu_last_total
        _sys_cpu_last_idle = idle_t
        _sys_cpu_last_total = total
        if total_d <= 0:
            return None
        return max(0.0, min(100.0, (1.0 - idle_d / total_d) * 100.0))
    except Exception:
        return None


def get_system_memory_status():
    """返回整机内存 (used_mb, total_mb, percent_used)；非 Windows 或失败返回 None。"""
    if os.name != 'nt':
        return None
    try:
        import ctypes
        from ctypes import wintypes

        class MEMORYSTATUSEX(ctypes.Structure):
            _fields_ = [
                ('dwLength', wintypes.DWORD),
                ('dwMemoryLoad', wintypes.DWORD),
                ('ullTotalPhys', ctypes.c_ulonglong),
                ('ullAvailPhys', ctypes.c_ulonglong),
                ('ullTotalPageFile', ctypes.c_ulonglong),
                ('ullAvailPageFile', ctypes.c_ulonglong),
                ('ullTotalVirtual', ctypes.c_ulonglong),
                ('ullAvailVirtual', ctypes.c_ulonglong),
                ('ullAvailExtendedVirtual', ctypes.c_ulonglong),
            ]

        stat = MEMORYSTATUSEX()
        stat.dwLength = ctypes.sizeof(stat)
        if not ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(stat)):
            return None
        total_mb = stat.ullTotalPhys / (1024 * 1024)
        used_mb = (stat.ullTotalPhys - stat.ullAvailPhys) / (1024 * 1024)
        return (used_mb, total_mb, int(stat.dwMemoryLoad))
    except Exception:
        return None


def get_system_memory_details():
    """返回整机物理内存与提交内存详情字典；非 Windows 或失败返回 None。"""
    if os.name != 'nt':
        return None
    try:
        import ctypes
        from ctypes import wintypes

        class MEMORYSTATUSEX(ctypes.Structure):
            _fields_ = [
                ('dwLength', wintypes.DWORD),
                ('dwMemoryLoad', wintypes.DWORD),
                ('ullTotalPhys', ctypes.c_ulonglong),
                ('ullAvailPhys', ctypes.c_ulonglong),
                ('ullTotalPageFile', ctypes.c_ulonglong),
                ('ullAvailPageFile', ctypes.c_ulonglong),
                ('ullTotalVirtual', ctypes.c_ulonglong),
                ('ullAvailVirtual', ctypes.c_ulonglong),
                ('ullAvailExtendedVirtual', ctypes.c_ulonglong),
            ]

        stat = MEMORYSTATUSEX()
        stat.dwLength = ctypes.sizeof(stat)
        if not ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(stat)):
            return None
        mb = 1024 * 1024
        total_mb = stat.ullTotalPhys / mb
        avail_mb = stat.ullAvailPhys / mb
        used_mb = max(0.0, total_mb - avail_mb)
        commit_total_mb = stat.ullTotalPageFile / mb
        commit_avail_mb = stat.ullAvailPageFile / mb
        commit_used_mb = max(0.0, commit_total_mb - commit_avail_mb)
        commit_pct = int(round((commit_used_mb / commit_total_mb) * 100)) if commit_total_mb > 0 else 0
        return {
            'used_mb': used_mb,
            'avail_mb': avail_mb,
            'total_mb': total_mb,
            'percent': int(stat.dwMemoryLoad),
            'commit_used_mb': commit_used_mb,
            'commit_total_mb': commit_total_mb,
            'commit_percent': max(0, min(100, commit_pct)),
        }
    except Exception:
        return None


def get_top_memory_processes(limit=8):
    """按进程名汇总工作集内存占用，返回占用最高的若干项：[{name, count, working_set_mb, private_mb}]。"""
    api = _WIN_PROCESS_API
    if api is None or limit <= 0:
        return []
    snap = None
    try:
        snap = api.kernel32.CreateToolhelp32Snapshot(0x00000002, 0)  # TH32CS_SNAPPROCESS
        invalid_handle = (1 << (api.ctypes.sizeof(api.wintypes.HANDLE) * 8)) - 1
        if not snap or snap == invalid_handle:
            snap = None
            return []
        entry = api.ProcessEntry()
        entry.dwSize = api.ctypes.sizeof(entry)
        if not api.kernel32.Process32FirstW(snap, api.ctypes.byref(entry)):
            return []
        grouped = {}
        while True:
            pid = int(entry.th32ProcessID)
            name = str(entry.szExeFile or '').strip()
            if pid > 0 and name:
                # PROCESS_QUERY_LIMITED_INFORMATION | PROCESS_VM_READ
                handle = api.kernel32.OpenProcess(0x1010, False, pid)
                if not handle:
                    handle = api.kernel32.OpenProcess(0x1000, False, pid)
                if handle:
                    try:
                        counters = _process_counters(handle)
                        if counters is not None:
                            ws_mb = float(counters.WorkingSetSize) / (1024 * 1024)
                            priv_mb = float(counters.PrivateUsage) / (1024 * 1024)
                            key = name.casefold()
                            item = grouped.get(key)
                            if item is None:
                                grouped[key] = {
                                    'name': name,
                                    'count': 1,
                                    'working_set_mb': ws_mb,
                                    'private_mb': priv_mb,
                                }
                            else:
                                item['count'] += 1
                                item['working_set_mb'] += ws_mb
                                item['private_mb'] += priv_mb
                    finally:
                        api.kernel32.CloseHandle(handle)
            if not api.kernel32.Process32NextW(snap, api.ctypes.byref(entry)):
                break
        rows = sorted(grouped.values(), key=lambda r: (r['working_set_mb'], r['private_mb']), reverse=True)
        for row in rows:
            row['working_set_mb'] = round(row['working_set_mb'], 1)
            row['private_mb'] = round(row['private_mb'], 1)
        return rows[:int(limit)]
    except Exception:
        return []
    finally:
        if snap:
            try:
                api.kernel32.CloseHandle(snap)
            except Exception:
                pass


# 启动外部进程时与当前进程解耦，避免主程序退出时连带关闭子进程
_DETACHED_FLAGS = 0
_NEW_PROCESS_GROUP = 0
_BREAKAWAY_FROM_JOB = 0
if os.name == 'nt':
    _DETACHED_FLAGS = getattr(subprocess, "DETACHED_PROCESS", 0x00000008)
    _NEW_PROCESS_GROUP = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0x00000200)
    # break away 确保即使当前进程被放入 Job 对象，子进程也能独立存活
    _BREAKAWAY_FROM_JOB = 0x01000000


def launch_detached(cmd, cwd=None, extra_creationflags=0):
    """以与主进程解耦的方式启动外部程序，确保主进程退出后子进程仍然存活。

    在 VS Code / CI 等受限 Job Object 环境下，CREATE_BREAKAWAY_FROM_JOB 会被拒绝
    （ERROR_ACCESS_DENIED）。此时自动降级到 ShellExecuteW，Shell 进程本身在 Job
    之外创建新进程，完全独立于父进程的生命周期。
    """
    if os.name == 'nt':
        flags = _DETACHED_FLAGS | _NEW_PROCESS_GROUP | _BREAKAWAY_FROM_JOB | extra_creationflags
        try:
            return subprocess.Popen(cmd, cwd=cwd, creationflags=flags, close_fds=True)
        except OSError:
            # Job Object 不允许 breakaway —— 改用 ShellExecuteW（经由 Shell 创建，天然在 Job 外）
            exe = cmd[0] if isinstance(cmd, list) else cmd
            params = subprocess.list2cmdline(cmd[1:]) if isinstance(cmd, list) and len(cmd) > 1 else None
            try:
                import ctypes
                ctypes.windll.shell32.ShellExecuteW(
                    None, 'open', exe, params, cwd, 1  # 1 = SW_SHOWNORMAL
                )
                return None  # ShellExecuteW 不返回 Popen 对象
            except Exception:
                # 最终兜底：cmd /c start "" 也能从 Job Object 解脱
                start_cmd = ['cmd.exe', '/c', 'start', '""'] + (cmd if isinstance(cmd, list) else [cmd])
                return subprocess.Popen(start_cmd, cwd=cwd, close_fds=True)
    # 非 Windows 环境使用新 session，避免收到父进程信号
    return subprocess.Popen(cmd, cwd=cwd, start_new_session=True, close_fds=True)


def launch_detached_async(cmd, cwd=None, extra_creationflags=0):
    """在后台守护线程执行 launch_detached，避免 CreateProcess（及 Job Object 降级链）
    在 UI 线程阻塞。仅用于 fire-and-forget 场景（不使用返回的 Popen）。

    子进程一旦创建即与父进程解耦（DETACHED/BREAKAWAY），后台线程随即结束不影响其存活。
    调用方应先在 UI 线程完成校验（路径/可执行文件存在性）再调用本函数，以便错误提示仍能弹出。"""
    def _worker():
        try:
            launch_detached(cmd, cwd=cwd, extra_creationflags=extra_creationflags)
        except Exception as e:
            debug_print(f"[launch_detached_async] failed for {cmd!r}: {e}")
    try:
        threading.Thread(target=_worker, daemon=True).start()
    except Exception as e:
        # 线程创建失败极罕见：退回同步启动，保证功能可用
        debug_print(f"[launch_detached_async] thread start failed, fallback sync: {e}")
        try:
            launch_detached(cmd, cwd=cwd, extra_creationflags=extra_creationflags)
        except Exception as e2:
            debug_print(f"[launch_detached_async] sync fallback failed: {e2}")


def normalize_external_launch_dir(path):
    if not path:
        return None
    return os.path.normpath(path) if os.name == 'nt' else path


def find_git_install_root():
    git_root_candidates = [
        r"C:\Program Files\Git",
        r"C:\Program Files (x86)\Git",
        os.path.expandvars(r"%PROGRAMFILES%\Git"),
        os.path.expandvars(r"%PROGRAMFILES(X86)%\Git"),
    ]
    return next((path for path in git_root_candidates if os.path.isdir(path)), None)


def find_git_executable():
    """优先返回直接可执行的主 git.exe（如 mingw64\\bin\\git.exe），避免 cmd\\git.exe 包装层再派生子进程。"""
    git_root = find_git_install_root()
    if git_root:
        for rel in (('mingw64', 'bin', 'git.exe'), ('mingw32', 'bin', 'git.exe'),
                    ('bin', 'git.exe'), ('cmd', 'git.exe')):
            candidate = os.path.join(git_root, *rel)
            if os.path.isfile(candidate):
                return candidate
    return 'git.exe'


def launch_shell_tool(tool_name, cwd=None):
    cwd = normalize_external_launch_dir(cwd)

    if tool_name in ('cmd', 'powershell', 'git-bash'):
        if not cwd or not os.path.isdir(cwd):
            raise FileNotFoundError(tr("当前路径无效，无法启动终端"))

    # 使用 CREATE_NEW_CONSOLE | CREATE_NEW_PROCESS_GROUP | CREATE_BREAKAWAY_FROM_JOB
    # 确保启动的终端/程序在 TabEx 退出后仍然存活
    # 注意：CREATE_NEW_CONSOLE 和 DETACHED_PROCESS 互斥，终端需要 console 所以不用 DETACHED
    _DETACH_CONSOLE = (getattr(subprocess, 'CREATE_NEW_CONSOLE', 0x00000010)
                       | _NEW_PROCESS_GROUP | _BREAKAWAY_FROM_JOB)

    def _spawn_console_async(argv):
        """在后台守护线程创建带新控制台的进程，避免 CreateProcess 阻塞 UI 线程。
        路径/工具校验已在上方同步完成，故此处异常仅记录日志。"""
        def _worker():
            try:
                subprocess.Popen(argv, creationflags=_DETACH_CONSOLE, close_fds=True, cwd=cwd)
            except Exception as e:
                debug_print(f"[launch_shell_tool] async spawn failed for {argv!r}: {e}")
        try:
            threading.Thread(target=_worker, daemon=True).start()
        except Exception:
            _worker()  # 线程创建失败：退回同步

    if tool_name == 'cmd':
        _spawn_console_async(['cmd.exe', '/K', 'cd', '/d', cwd])
        return None

    if tool_name == 'powershell':
        escaped_dir = cwd.replace("'", "''")
        _spawn_console_async(['powershell.exe', '-NoExit', '-Command', f"Set-Location -LiteralPath '{escaped_dir}'"])
        return None

    if tool_name == 'git-bash':
        git_root = find_git_install_root()
        if not git_root:
            raise FileNotFoundError(tr("未找到 Git Bash，请确认已安装 Git for Windows"))
        git_bash_exe = os.path.join(git_root, 'git-bash.exe')
        if not os.path.exists(git_bash_exe):
            raise FileNotFoundError(tr("未找到可用的 Git Bash 可执行文件"))
        launch_detached_async([git_bash_exe, f'--cd={cwd}'], cwd=cwd)
        return None

    if tool_name == 'calculator':
        if os.name != 'nt':
            raise OSError(tr("当前系统不支持打开计算器"))
        launch_detached_async(['calc.exe'])
        return None

    raise ValueError(f"Unsupported tool: {tool_name}")


def create_http_session(allow_insecure=False):
    """返回 requests 会话：校验证书时同时信任 certifi 与 Windows 证书库（含企业内网根证书）。"""
    import requests
    session = requests.Session()
    if allow_insecure:
        import urllib3
        urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
        session.verify = False
        return session

    import ssl
    from requests.adapters import HTTPAdapter
    # Windows 下默认上下文会加载系统 ROOT/CA 证书库；再补上 certifi 以覆盖系统尚未缓存的公共根证书
    context = ssl.create_default_context()
    try:
        import certifi
        context.load_verify_locations(certifi.where())
    except Exception as error:
        debug_print(f"[HTTP] certifi bundle unavailable: {error}")

    class _SystemTrustAdapter(HTTPAdapter):
        def init_poolmanager(self, *args, **kwargs):
            kwargs['ssl_context'] = context
            return super().init_poolmanager(*args, **kwargs)

        def proxy_manager_for(self, proxy, **proxy_kwargs):
            proxy_kwargs['ssl_context'] = context
            return super().proxy_manager_for(proxy, **proxy_kwargs)

    session.mount('https://', _SystemTrustAdapter())
    return session


# ==================== 开机启动快捷方式 ====================
STARTUP_SHORTCUT_NAME = "TabEx.lnk"
LEGACY_STARTUP_SHORTCUT_NAME = "TabExplorer.lnk"


def get_startup_shortcut_paths():
    startup_folder = os.path.join(
        os.environ.get('APPDATA', ''), 'Microsoft', 'Windows', 'Start Menu', 'Programs', 'Startup'
    )
    return tuple(os.path.join(startup_folder, name)
                 for name in (STARTUP_SHORTCUT_NAME, LEGACY_STARTUP_SHORTCUT_NAME))


def get_startup_shortcut_path():
    current, legacy = get_startup_shortcut_paths()
    return legacy if not os.path.exists(current) and os.path.exists(legacy) else current


def read_shortcut_target(shortcut_path):
    """返回 .lnk 指向的目标路径；读取失败返回空字符串。"""
    try:
        from win32com.client import Dispatch
        return str(Dispatch('WScript.Shell').CreateShortCut(shortcut_path).Targetpath or '')
    except Exception as error:
        debug_print(f"[Startup] read shortcut failed: {error}")
        return ''


def write_startup_shortcut(exe_path, shortcut_path=None, arguments=''):
    from win32com.client import Dispatch
    shortcut = Dispatch('WScript.Shell').CreateShortCut(shortcut_path or get_startup_shortcut_path())
    shortcut.Targetpath = exe_path
    shortcut.Arguments = arguments
    shortcut.WorkingDirectory = os.path.dirname(exe_path)
    shortcut.IconLocation = exe_path
    shortcut.save()


def same_file_path(first, second):
    if not first or not second:
        return False
    return os.path.normcase(os.path.abspath(first)) == os.path.normcase(os.path.abspath(second))


def repair_stale_startup_shortcut(exe_path, shortcut_path=None):
    """开机启动快捷方式指向的程序已不存在（EXE 被移动）时改指向当前程序；返回是否修改。

    旧目标仍存在时不改动，避免临时运行的其他副本抢走开机启动。"""
    shortcut_path = shortcut_path or get_startup_shortcut_path()
    if not exe_path or not os.path.isfile(shortcut_path):
        return False
    target = read_shortcut_target(shortcut_path)
    if not target or same_file_path(target, exe_path) or os.path.exists(target):
        return False
    try:
        write_startup_shortcut(exe_path, shortcut_path)
    except Exception as error:
        debug_print(f"[Startup] repair shortcut failed: {error}")
        return False
    debug_print(f"[Startup] shortcut retargeted: {target} -> {exe_path}")
    return True


def is_supported_title_shortcut_path(path):
    return isinstance(path, str) and bool(path) and os.path.isfile(path) and path.lower().endswith(TITLE_SHORTCUT_EXTENSIONS)


def normalize_terminal_tool_name(tool_name, default='cmd'):
    if not isinstance(tool_name, str):
        return default
    value = tool_name.strip().lower()
    alias_map = {
        'cmd': 'cmd',
        'command prompt': 'cmd',
        'powershell': 'powershell',
        'ps': 'powershell',
        'pwsh': 'powershell',
        'git bash': 'git-bash',
        'git-bash': 'git-bash',
        'bash': 'git-bash',
    }
    normalized = alias_map.get(value, value)
    return normalized if normalized in SUPPORTED_TERMINAL_TOOLS else default


# ==================== 异步文件夹大小检查线程 ====================
_retained_background_threads = set()


def _retain_thread_until_finished(worker):
    if worker in _retained_background_threads:
        return
    worker.setParent(None)
    _retained_background_threads.add(worker)

    def release():
        if worker not in _retained_background_threads:
            return
        _retained_background_threads.discard(worker)
        worker.deleteLater()

    worker.finished.connect(release)
    if not worker.isRunning():
        try:
            worker.finished.disconnect(release)
        except (TypeError, RuntimeError):
            pass
        release()


def _thread_name_summary(limit=10):
    """按去掉末尾编号后的线程名计数，用于在诊断记录中发现线程堆积。"""
    import re
    from collections import Counter
    names = Counter(re.sub(r'[-_ ]?\d+$', '', thread.name) for thread in threading.enumerate())
    return dict(names.most_common(limit))


# Optional native hit-test support (Windows)
try:
    import ctypes
    import win32gui
    import win32con
    HAS_PYWIN = True
except Exception:
    HAS_PYWIN = False

# Windows API for monitoring new Explorer windows
if HAS_PYWIN:
    try:
        import ctypes.wintypes as wintypes
        user32 = ctypes.windll.user32
        ole32 = ctypes.windll.ole32
        
        # Constants for SetWinEventHook
        EVENT_OBJECT_CREATE = 0x8000
        EVENT_SYSTEM_FOREGROUND = 0x0003
        WINEVENT_OUTOFCONTEXT = 0x0000
        
        # Define callback type
        WinEventProcType = ctypes.WINFUNCTYPE(
            None,
            wintypes.HANDLE,
            wintypes.DWORD,
            wintypes.HWND,
            wintypes.LONG,
            wintypes.LONG,
            wintypes.DWORD,
            wintypes.DWORD
        )
    except Exception as e:
        debug_print(f"Failed to setup Windows API monitoring: {e}")
