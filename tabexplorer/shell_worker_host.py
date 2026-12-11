"""Asynchronous, idle-gated host for an isolated Shell view worker."""

import json
import os
import sys
import uuid

from PyQt5 import sip
from PyQt5.QtCore import QCoreApplication, QObject, QProcess, QProcessEnvironment, QTimer, pyqtSignal
from PyQt5.QtNetwork import QLocalServer

from . import debuglog as _debuglog
from .debuglog import debug_print
from .git_overlay import _system_idle
from .paths import is_slow_path
from .shell_worker_job import ShellWorkerJob


_RETAINED_PROCESSES = set()
_MAX_MESSAGE = 65536
_KEEP_RUNNING_CPU_PERCENT = 60.0
_quit_hook_installed = False


def release_retained_processes():
    """End and free killed workers still waiting for their exit signal; a leftover QProcess crashes at exit."""
    for process in list(_RETAINED_PROCESSES):
        _RETAINED_PROCESSES.discard(process)
        if sip.isdeleted(process):
            continue
        if process.state() != QProcess.NotRunning:
            process.kill()
            process.waitForFinished(1000)
        sip.delete(process)


def _retain_process(process):
    global _quit_hook_installed
    process.setParent(None)
    if process.state() == QProcess.NotRunning:
        process.deleteLater()
        return
    _RETAINED_PROCESSES.add(process)
    application = QCoreApplication.instance()
    if application is not None and not _quit_hook_installed:
        application.aboutToQuit.connect(release_retained_processes)
        _quit_hook_installed = True

    def release(*_args):
        if process.state() == QProcess.NotRunning:
            _RETAINED_PROCESSES.discard(process)
            process.deleteLater()

    process.finished.connect(release)
    process.errorOccurred.connect(release)
    release()


class ShellViewWorker(QObject):
    """Controller for one isolated Shell view process, used by the opt-in background warm-up."""

    message_received = pyqtSignal(dict)
    selection_received = pyqtSignal(int, list)
    selection_failed = pyqtSignal(int, str)
    failed = pyqtSignal(str)
    cancelled = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self._phase = 'new'
        self._job = None
        self._server = None
        self._process = None
        self._socket = None
        self._buffer = b''
        self._target = None
        self._foreground = False
        self._promotion_requested = False
        self._ready_message = None
        self._current_url = ''
        self._selection_request = None
        self._next_request = 2
        self._deadline = QTimer(self)
        self._deadline.setSingleShot(True)
        self._deadline.timeout.connect(lambda: self._fail('Shell worker timed out'))
        self._idle_guard = QTimer(self)
        self._idle_guard.setInterval(1000)
        self._idle_guard.timeout.connect(self._check_idle)
        self._selection_deadline = QTimer(self)
        self._selection_deadline.setSingleShot(True)
        self._selection_deadline.timeout.connect(lambda: self._fail('Shell selection query timed out'))

    def start(self, hwnd, width, height, path):
        if self._phase != 'new':
            raise RuntimeError('Shell worker already started')
        if (any(type(value) is not int or value <= 0 for value in (hwnd, width, height))
                or not isinstance(path, str) or not os.path.isabs(path) or is_slow_path(path)):
            raise ValueError('Shell worker requires a local path and a valid host window size')
        if not _system_idle():
            return False
        self._target = (hwnd, width, height, path)
        self._server = QLocalServer(self)
        self._server.setSocketOptions(QLocalServer.UserAccessOption)
        server_name = 'TabExShellWorker-' + uuid.uuid4().hex
        if not self._server.listen(server_name):
            message = self._server.errorString()
            self.stop()
            raise RuntimeError('Cannot create Shell worker server: ' + message)
        try:
            self._job = ShellWorkerJob(100)
        except (OSError, RuntimeError, ValueError):
            self.stop()
            raise
        self._server.newConnection.connect(self._connected)
        self._process = QProcess(self)
        environment = QProcessEnvironment.systemEnvironment()
        environment.insert('TABEX_DEBUG_MODE', '1' if _debuglog._DEBUG_MODE else '0')
        self._process.setProcessEnvironment(environment)
        self._process.finished.connect(self._exited)
        self._process.errorOccurred.connect(self._process_error)
        args = ['--shell-worker', self._job.name, server_name, str(os.getpid())]
        if not getattr(sys, 'frozen', False):
            args.insert(0, os.path.join(os.path.dirname(os.path.dirname(__file__)), 'TabEx.py'))
        self._phase = 'launching'
        self._deadline.start(120000)
        self._idle_guard.start()
        self._process.start(sys.executable, args)
        return True

    def _connected(self):
        socket = self._server.nextPendingConnection()
        if self._socket is not None or socket is None:
            if socket is not None:
                socket.abort()
                socket.deleteLater()
            self._fail('Unexpected Shell worker connection')
            return
        self._socket = socket
        socket.readyRead.connect(self._read)
        socket.disconnected.connect(self._disconnected)

    def _send(self, **message):
        if self._socket is None:
            raise RuntimeError('Shell worker is not connected')
        data = (json.dumps(message, ensure_ascii=False) + '\n').encode('utf-8')
        if self._socket.write(data) != len(data):
            raise RuntimeError('Cannot write to Shell worker')

    def request_selection(self):
        return self._request_selection_operation('get_selection')

    def select_item(self, name):
        if not isinstance(name, str) or not name or os.path.basename(name) != name:
            raise ValueError('Shell item name must be a single filename')
        return self._request_selection_operation('select', name=name)

    def promote(self):
        if self._phase not in ('launching', 'starting', 'navigating', 'ready', 'promoting'):
            raise RuntimeError('Shell view is not ready for foreground use')
        if self._selection_request is not None:
            raise RuntimeError('Shell selection is in progress')
        if self._foreground or self._promotion_requested:
            return
        try:
            self._job.set_cpu_rate(500)
            self._promotion_requested = True
            self._idle_guard.stop()
            if self._phase == 'ready':
                self._send_promotion()
        except (OSError, RuntimeError) as error:
            self._fail('Cannot promote Shell worker: ' + str(error))
            raise

    def _send_promotion(self):
        self._phase = 'promoting'
        self._deadline.start(10000)
        self._send(action='foreground')

    def _request_selection_operation(self, action, **details):
        if self._phase != 'ready' or self._selection_request is not None:
            raise RuntimeError('Shell view is not ready for a selection query')
        request = self._next_request
        self._next_request += 1
        self._selection_request = (request, self._current_url, action)
        try:
            self._send(action=action, request=request, **details)
        except RuntimeError:
            self._selection_request = None
            raise
        self._selection_deadline.start(10000)
        return request

    def _read(self):
        self._buffer += bytes(self._socket.readAll())
        while b'\n' in self._buffer:
            line, self._buffer = self._buffer.split(b'\n', 1)
            if len(line) > _MAX_MESSAGE:
                self._fail('Shell worker response is too large')
                return
            try:
                message = json.loads(line.decode('utf-8'))
                if not isinstance(message, dict):
                    raise ValueError('Expected an object')
                self._handle(message)
            except (UnicodeError, ValueError, TypeError, RuntimeError) as error:
                self._fail('Invalid Shell worker response: ' + str(error))
                return
            if self._phase in ('stopped', 'failed'):
                return
        if len(self._buffer) > _MAX_MESSAGE:
            self._fail('Shell worker response is too large')

    def _handle(self, message):
        name = message.get('event')
        if name == 'ready' and self._phase == 'launching':
            self._phase = 'starting'
            hwnd, width, height, _path = self._target
            self._send(action='start', parent=hwnd, width=width, height=height)
        elif (name == 'started' and self._phase == 'starting'
              and type(message.get('hwnd')) is int and message['hwnd'] > 0):
            self._phase = 'navigating'
            self._send(action='navigate', path=self._target[3], request=1)
        elif name == 'navigated' and self._phase == 'navigating' and message.get('request') == 1:
            expected_url = 'file:///' + os.path.normpath(self._target[3]).replace('\\', '/')
            if not isinstance(message.get('url'), str) or message['url'].casefold() != expected_url.casefold():
                raise ValueError('Shell view navigated to a different path')
            self._current_url = message['url']
            self._deadline.stop()
            self._idle_guard.stop()
            if self._promotion_requested:
                self._ready_message = message
                self._send_promotion()
            else:
                self._phase = 'ready'
                self.message_received.emit(message)
        elif name == 'navigated' and self._phase == 'ready' and message.get('request') is None:
            url = message.get('url')
            if not isinstance(url, str) or not url:
                raise ValueError('Invalid Shell navigation URL')
            self._current_url = url
            self._cancel_selection('Shell view navigated during selection query')
            self.message_received.emit(message)
        elif name == 'foreground' and self._phase == 'promoting':
            self._foreground = True
            self._phase = 'ready'
            self._deadline.stop()
            if self._ready_message is not None:
                ready, self._ready_message = self._ready_message, None
                self.message_received.emit(ready)
            self.message_received.emit(message)
        elif name in ('selected_paths', 'selection') and self._phase == 'ready':
            pending = self._selection_request
            if pending is None or message.get('request') != pending[0]:
                debug_print('[ShellWorker] Ignoring stale selection response')
                return
            expected_event = 'selected_paths' if pending[2] == 'get_selection' else 'selection'
            if name != expected_event:
                raise ValueError('Unexpected Shell selection response')
            paths, url = message.get('paths'), message.get('url')
            if (not isinstance(url, str) or url != pending[1] or url != self._current_url
                    or not isinstance(paths, list)
                    or not all(isinstance(path, str) and path for path in paths)):
                raise ValueError('Invalid or stale Shell selection response')
            if name == 'selection':
                if type(message.get('selected')) is not bool:
                    raise ValueError('Invalid Shell selection status')
                if not message['selected']:
                    self._selection_request = None
                    self._selection_deadline.stop()
                    self.selection_failed.emit(pending[0], 'Shell item could not be selected')
                    return
                if not paths:
                    raise ValueError('Shell selection has no filesystem path')
            self._selection_request = None
            self._selection_deadline.stop()
            self.selection_received.emit(pending[0], paths)
        elif name == 'navigation_failed' and self._phase == 'navigating':
            self._fail(f"Shell navigation failed: {message.get('hresult')}")
        elif name == 'error':
            self._fail('Shell worker error: ' + str(message.get('message')))
        else:
            raise ValueError('Unexpected event or worker state')

    def _check_idle(self):
        # Starting needs a quiet system; a running worker only yields to real activity, not to the small
        # CPU rise that its own start-up causes.
        if not _system_idle(_KEEP_RUNNING_CPU_PERCENT):
            debug_print('[ShellWorker] Cancelled: user input or high CPU load')
            self.stop()
            self.cancelled.emit()

    def _process_error(self, _error):
        if self._phase not in ('stopped', 'failed'):
            self._fail('Shell worker process error: ' + self._process.errorString())

    def _exited(self, code, _status):
        if self._phase not in ('stopped', 'failed'):
            stderr = bytes(self._process.readAllStandardError()).decode('utf-8', 'replace')[-2000:]
            self._fail(f'Shell worker exited ({code}): {stderr}')

    def _disconnected(self):
        if self._phase not in ('stopped', 'failed'):
            self._fail('Shell worker disconnected')

    def _fail(self, message):
        debug_print('[ShellWorker] ' + message)
        self.stop()
        self._phase = 'failed'
        self.failed.emit(message)

    def _cancel_selection(self, reason):
        pending, self._selection_request = self._selection_request, None
        self._selection_deadline.stop()
        if pending is not None:
            self.selection_failed.emit(pending[0], reason)

    def stop(self):
        if self._phase == 'stopped':
            return
        self._phase = 'stopped'
        close_error = None
        self._deadline.stop()
        self._idle_guard.stop()
        self._cancel_selection('Shell worker stopped')
        if self._socket is not None:
            self._socket.abort()
            self._socket.deleteLater()
            self._socket = None
        if self._server is not None:
            self._server.close()
            self._server.deleteLater()
            self._server = None
        if self._job is not None:
            try:
                self._job.close()
            except OSError as error:
                close_error = error
            self._job = None
        if self._process is not None:
            process, self._process = self._process, None
            if process.state() != QProcess.NotRunning:
                process.kill()
            _retain_process(process)
        if close_error is not None:
            message = 'Cannot close Shell worker job: ' + str(close_error)
            debug_print('[ShellWorker] ' + message)
            self.failed.emit(message)
