"""常驻预览进程：主程序启动后预热一个隔离的预览进程，空格预览时通过本地命名管道直接投递路径，
省去每次重新启动 Python/Qt 的冷启动开销；预览进程崩溃或无响应时由调用方回退为一次性进程。"""

import json
import os
import secrets
import subprocess
import sys

from PyQt5.QtNetwork import QLocalSocket

from .debuglog import debug_print

CONNECT_TIMEOUT_MS = 300
REPLY_TIMEOUT_MS = 1500
MAX_REQUEST_BYTES = 65536


def preview_base_command():
    command = [sys.executable]
    if not getattr(sys, 'frozen', False):
        command.append(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'TabEx.py'))
    return command


def encode_request(message):
    data = (json.dumps(message, ensure_ascii=True) + '\n').encode('ascii')
    if len(data) > MAX_REQUEST_BYTES:
        raise ValueError('Preview request is too large')
    return data


def decode_request(data):
    message = json.loads(bytes(data).decode('ascii'))
    if not isinstance(message, dict):
        raise ValueError('Invalid preview request')
    return message


class PreviewHost:
    def __init__(self, popen=None):
        self._popen = popen or subprocess.Popen
        self._process = None
        self._name = f'TabExPreview-{os.getpid()}-{secrets.token_hex(8)}'

    @property
    def name(self):
        return self._name

    def is_running(self):
        return self._process is not None and self._process.poll() is None

    def start(self):
        if self.is_running():
            return True
        command = preview_base_command() + ['--preview-server', self._name, str(os.getpid())]
        try:
            self._process = self._popen(command, close_fds=True,
                                        creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
        except OSError as error:
            debug_print(f"[PreviewHost] start failed: {error}")
            self._process = None
            return False
        debug_print(f"[PreviewHost] started resident preview pid={self._process.pid}")
        return True

    def stop(self):
        process, self._process = self._process, None
        if process is not None and process.poll() is None:
            try:
                process.terminate()
            except OSError:
                pass

    def send(self, message):
        """投递请求并等待确认；任何失败都返回 False，由调用方回退。"""
        if not self.is_running():
            return False
        try:
            import ctypes
            ctypes.windll.user32.AllowSetForegroundWindow(self._process.pid)
        except (AttributeError, OSError):
            pass
        socket = QLocalSocket()
        socket.connectToServer(self._name)
        try:
            if not socket.waitForConnected(CONNECT_TIMEOUT_MS):
                return False
            socket.write(encode_request(message))
            if not socket.waitForBytesWritten(REPLY_TIMEOUT_MS):
                return False
            reply = bytearray()
            while not reply.endswith(b'\n'):
                if not socket.waitForReadyRead(REPLY_TIMEOUT_MS):
                    return False
                reply.extend(bytes(socket.readAll()))
                if len(reply) > 1024:
                    return False
            return reply.strip() == b'ok'
        except ValueError as error:
            debug_print(f"[PreviewHost] request rejected: {error}")
            return False
        finally:
            socket.abort()

    def open(self, path, language, theme, documents_enabled):
        return self.send({'path': path, 'language': language, 'theme': theme,
                          'documents': bool(documents_enabled)})
