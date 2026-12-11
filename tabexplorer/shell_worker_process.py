"""Isolated native Shell view process; not yet integrated with TabEx tabs."""

import ctypes
import ctypes.wintypes as wt
import json
import os
import sys

from .shell_worker_job import join_shell_worker_job


_MAX_MESSAGE = 65536


def _set_background(enabled):
    kernel = ctypes.WinDLL('kernel32', use_last_error=True)
    kernel.GetCurrentProcess.restype = wt.HANDLE
    kernel.SetPriorityClass.argtypes = [wt.HANDLE, wt.DWORD]
    kernel.SetPriorityClass.restype = wt.BOOL
    mode = 0x00100000 if enabled else 0x00200000
    if not kernel.SetPriorityClass(kernel.GetCurrentProcess(), mode):
        raise ctypes.WinError(ctypes.get_last_error())


def _embed_window(hwnd, parent, owner_pid):
    user = ctypes.WinDLL('user32', use_last_error=True)
    user.GetWindowThreadProcessId.argtypes = [wt.HWND, ctypes.POINTER(wt.DWORD)]
    user.GetWindowThreadProcessId.restype = wt.DWORD
    user.GetWindowLongPtrW.argtypes = [wt.HWND, ctypes.c_int]
    user.GetWindowLongPtrW.restype = ctypes.c_ssize_t
    user.SetWindowLongPtrW.argtypes = [wt.HWND, ctypes.c_int, ctypes.c_ssize_t]
    user.SetWindowLongPtrW.restype = ctypes.c_ssize_t
    user.SetParent.argtypes = [wt.HWND, wt.HWND]
    user.SetParent.restype = wt.HWND
    user.GetParent.argtypes = [wt.HWND]
    user.GetParent.restype = wt.HWND
    pid = wt.DWORD()
    if not user.GetWindowThreadProcessId(parent, ctypes.byref(pid)):
        raise ctypes.WinError(ctypes.get_last_error())
    if pid.value != owner_pid:
        raise ValueError('Shell view parent is not owned by the requesting process')
    ctypes.set_last_error(0)
    style = user.GetWindowLongPtrW(hwnd, -16)
    if not style and ctypes.get_last_error():
        raise ctypes.WinError(ctypes.get_last_error())
    ctypes.set_last_error(0)
    previous = user.SetWindowLongPtrW(hwnd, -16, (style & ~0x80000000) | 0x40000000)
    if not previous and ctypes.get_last_error():
        raise ctypes.WinError(ctypes.get_last_error())
    ctypes.set_last_error(0)
    user.SetParent(hwnd, parent)
    if user.GetParent(hwnd) != parent:
        raise ctypes.WinError(ctypes.get_last_error())


def main():
    if len(sys.argv) != 5:
        raise ValueError('Shell worker requires a job, local server and owner process ID')
    job_name, server_name, owner_pid = sys.argv[2], sys.argv[3], int(sys.argv[4])
    if owner_pid <= 0 or not server_name.startswith('TabExShellWorker-'):
        raise ValueError('Invalid Shell worker parameters')
    join_shell_worker_job(job_name)
    _set_background(True)

    from PyQt5.QtCore import QTimer, Qt
    from PyQt5.QtNetwork import QLocalSocket
    from PyQt5.QtWidgets import QApplication
    from .shell_operations import get_ieb_selected_paths, get_ieb_selection_count, select_ieb_item_by_name
    from .shellview import IExplorerBrowserWidget, _ieb_keyboard_filter

    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    app = QApplication([])
    app.setQuitOnLastWindowClosed(False)
    app.installNativeEventFilter(_ieb_keyboard_filter)
    socket = QLocalSocket()
    state = {'view': None, 'buffer': b'', 'request': None}

    def send(event, **details):
        data = (json.dumps({'event': event, **details}, ensure_ascii=False) + '\n').encode('utf-8')
        if socket.write(data) != len(data):
            raise RuntimeError('Cannot write Shell worker response')

    def completed(_unused, url):
        request = state['request']
        state['request'] = None
        send('navigated', request=request, url=url)

    def failed(path, hr):
        request = state['request']
        state['request'] = None
        send('navigation_failed', request=request, path=path, hresult=hr)

    def handle(message):
        if not isinstance(message, dict):
            raise ValueError('Expected a JSON object')
        action = message.get('action')
        if action == 'start':
            if state['view'] is not None:
                raise ValueError('Shell view already started')
            parent = message.get('parent')
            width, height = message.get('width'), message.get('height')
            if any(type(value) is not int or value <= 0 for value in (parent, width, height)):
                raise ValueError('Invalid Shell view parent or size')
            view = IExplorerBrowserWidget()
            state['view'] = view
            view.setWindowFlags(Qt.Tool | Qt.FramelessWindowHint)
            view.setAttribute(Qt.WA_ShowWithoutActivating)
            view.resize(width, height)
            hwnd = int(view.winId())
            _embed_window(hwnd, parent, owner_pid)
            view.NavigateComplete2.connect(completed)
            view.navigationFailed.connect(failed)
            view.show()
            send('started', hwnd=hwnd)
        elif action == 'navigate':
            view = state['view']
            path, request = message.get('path'), message.get('request')
            if view is None or not isinstance(path, str) or not path or type(request) is not int:
                raise ValueError('Invalid navigation request')
            if state['request'] is not None:
                raise RuntimeError('Shell navigation is already in progress')
            state['request'] = request
            view._navigate(path)
        elif action == 'select':
            view = state['view']
            name, request = message.get('name'), message.get('request')
            if (view is None or not view._has_view or not isinstance(name, str) or not name
                    or os.path.basename(name) != name or type(request) is not int):
                raise ValueError('Invalid selection request')
            if state['request'] is not None:
                raise RuntimeError('Shell navigation is still in progress')
            selected = select_ieb_item_by_name(view._browser, name)
            paths = get_ieb_selected_paths(view._browser) if selected else []
            if selected and not paths:
                raise RuntimeError('Cannot verify selected Shell item')
            send('selection', request=request, selected=selected,
                 url=view.property('LocationURL'), paths=paths)
        elif action == 'get_selection':
            view = state['view']
            request = message.get('request')
            if view is None or not view._has_view or type(request) is not int:
                raise ValueError('Invalid selection query')
            if state['request'] is not None:
                raise RuntimeError('Shell navigation is still in progress')
            count = get_ieb_selection_count(view._browser)
            if count is None:
                raise RuntimeError('Cannot read Shell selection count')
            paths = get_ieb_selected_paths(view._browser) if count else []
            if len(paths) != count:
                raise RuntimeError('Shell selection changed or includes non-filesystem items')
            send('selected_paths', request=request, url=view.property('LocationURL'), paths=paths)
        elif action == 'foreground':
            if state['view'] is None or state['request'] is not None:
                raise RuntimeError('Shell view is not ready for foreground use')
            _set_background(False)
            send('foreground')
        elif action == 'quit':
            app.quit()
        else:
            raise ValueError('Unknown Shell worker action')

    def read():
        state['buffer'] += bytes(socket.readAll())
        while b'\n' in state['buffer']:
            line, state['buffer'] = state['buffer'].split(b'\n', 1)
            if len(line) > _MAX_MESSAGE:
                send('error', message='Shell worker message too large')
                socket.disconnectFromServer()
                return
            try:
                handle(json.loads(line.decode('utf-8')))
            except (UnicodeError, ValueError, TypeError, RuntimeError, OSError) as error:
                send('error', message=str(error))
        if len(state['buffer']) > _MAX_MESSAGE:
            send('error', message='Shell worker message too large')
            socket.disconnectFromServer()

    def socket_error(_error):
        if os.environ.get('TABEX_DEBUG_MODE') == '1' and sys.stderr is not None:
            print('Shell worker IPC error: ' + socket.errorString(), file=sys.stderr, flush=True)
        QTimer.singleShot(0, lambda: app.exit(1))

    def connect_timeout():
        if socket.state() != QLocalSocket.ConnectedState:
            if os.environ.get('TABEX_DEBUG_MODE') == '1' and sys.stderr is not None:
                print('Shell worker IPC connection timed out', file=sys.stderr, flush=True)
            app.exit(1)

    socket.connected.connect(lambda: send('ready'))
    socket.readyRead.connect(read)
    socket.disconnected.connect(lambda: app.exit(1))
    socket.errorOccurred.connect(socket_error)
    socket.connectToServer(server_name)
    QTimer.singleShot(10000, connect_timeout)
    code = app.exec_()
    if state['view'] is not None:
        state['view'].cleanup()
    app.removeNativeEventFilter(_ieb_keyboard_filter)
    return code
