"""Job object resource limits for an isolated Shell view worker."""

import ctypes
import ctypes.wintypes as wt
import uuid


class _BasicLimits(ctypes.Structure):
    _fields_ = [
        ('process_user_time', ctypes.c_longlong),
        ('job_user_time', ctypes.c_longlong),
        ('flags', wt.DWORD),
        ('minimum_working_set', ctypes.c_size_t),
        ('maximum_working_set', ctypes.c_size_t),
        ('active_process_limit', wt.DWORD),
        ('affinity', ctypes.c_size_t),
        ('priority_class', wt.DWORD),
        ('scheduling_class', wt.DWORD),
    ]


class _IoCounters(ctypes.Structure):
    _fields_ = [(name, ctypes.c_ulonglong) for name in (
        'read_operations', 'write_operations', 'other_operations',
        'read_bytes', 'write_bytes', 'other_bytes',
    )]


class _ExtendedLimits(ctypes.Structure):
    _fields_ = [
        ('basic', _BasicLimits),
        ('io', _IoCounters),
        ('process_memory_limit', ctypes.c_size_t),
        ('job_memory_limit', ctypes.c_size_t),
        ('peak_process_memory', ctypes.c_size_t),
        ('peak_job_memory', ctypes.c_size_t),
    ]


class _CpuRate(ctypes.Structure):
    _fields_ = [('flags', wt.DWORD), ('rate', wt.DWORD)]


def _kernel():
    kernel = ctypes.WinDLL('kernel32', use_last_error=True)
    kernel.CreateJobObjectW.argtypes = [ctypes.c_void_p, wt.LPCWSTR]
    kernel.CreateJobObjectW.restype = wt.HANDLE
    kernel.OpenJobObjectW.argtypes = [wt.DWORD, wt.BOOL, wt.LPCWSTR]
    kernel.OpenJobObjectW.restype = wt.HANDLE
    kernel.SetInformationJobObject.argtypes = [wt.HANDLE, ctypes.c_int, ctypes.c_void_p, wt.DWORD]
    kernel.SetInformationJobObject.restype = wt.BOOL
    kernel.QueryInformationJobObject.argtypes = [
        wt.HANDLE, ctypes.c_int, ctypes.c_void_p, wt.DWORD, ctypes.c_void_p,
    ]
    kernel.QueryInformationJobObject.restype = wt.BOOL
    kernel.AssignProcessToJobObject.argtypes = [wt.HANDLE, wt.HANDLE]
    kernel.AssignProcessToJobObject.restype = wt.BOOL
    kernel.GetCurrentProcess.restype = wt.HANDLE
    kernel.CloseHandle.argtypes = [wt.HANDLE]
    kernel.CloseHandle.restype = wt.BOOL
    return kernel


def _set_info(kernel, handle, kind, value):
    if not kernel.SetInformationJobObject(handle, kind, ctypes.byref(value), ctypes.sizeof(value)):
        raise ctypes.WinError(ctypes.get_last_error())


class ShellWorkerJob:
    """Own a dedicated capped job; closing its last handle terminates its workers.

    The worker must join before it imports Qt or starts any Shell work. The
    owner must keep this object open for as long as that worker is needed.
    """

    def __init__(self, cpu_rate=100):
        self._kernel = _kernel()
        self._handle = None
        self.name = 'Local\\TabExShellWorker-' + uuid.uuid4().hex
        ctypes.set_last_error(0)
        handle = self._kernel.CreateJobObjectW(None, self.name)
        if not handle:
            raise ctypes.WinError(ctypes.get_last_error())
        self._handle = handle
        try:
            if ctypes.get_last_error() == 183:  # ERROR_ALREADY_EXISTS
                raise RuntimeError('Shell worker job name is already in use')
            limits = _ExtendedLimits()
            limits.basic.flags = 0x2000  # JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
            _set_info(self._kernel, handle, 9, limits)
            self.set_cpu_rate(cpu_rate)
        except BaseException:
            self.close()
            raise

    def set_cpu_rate(self, cpu_rate):
        if isinstance(cpu_rate, bool) or not isinstance(cpu_rate, int) or not 1 <= cpu_rate <= 10000:
            raise ValueError('CPU rate must be an integer in 1..10000')
        if self._handle is None:
            raise RuntimeError('Shell worker job is closed')
        _set_info(self._kernel, self._handle, 15, _CpuRate(0x1 | 0x4, cpu_rate))

    def close(self):
        if self._handle is not None:
            if not self._kernel.CloseHandle(self._handle):
                raise ctypes.WinError(ctypes.get_last_error())
            self._handle = None

    def __enter__(self):
        return self

    def __exit__(self, *_args):
        self.close()


def join_shell_worker_job(name):
    """Join the owner's capped job before initializing the Shell view."""
    if not isinstance(name, str) or not name.startswith('Local\\TabExShellWorker-'):
        raise ValueError('Invalid Shell worker job name')
    kernel = _kernel()
    handle = kernel.OpenJobObjectW(0x0001 | 0x0004, False, name)
    if not handle:
        raise ctypes.WinError(ctypes.get_last_error())
    try:
        cpu = _CpuRate()
        if not kernel.QueryInformationJobObject(handle, 15, ctypes.byref(cpu), ctypes.sizeof(cpu), None):
            raise ctypes.WinError(ctypes.get_last_error())
        if cpu.flags & 0x5 != 0x5 or not 1 <= cpu.rate <= 10000:
            raise RuntimeError('Shell worker job does not have a CPU hard cap')
        if not kernel.AssignProcessToJobObject(handle, kernel.GetCurrentProcess()):
            raise ctypes.WinError(ctypes.get_last_error())
    finally:
        if not kernel.CloseHandle(handle):
            raise ctypes.WinError(ctypes.get_last_error())
