"""Opt-in idle-time warm-up of the folders of tabs that have not been opened yet.

A separate, CPU-capped process browses each folder with a real hidden Shell view, so the operating
system's file, icon and Git status caches are warm when the tab is first opened. It never takes over
a tab's view, never runs while the user is active or the system is busy, and handles one folder at a time.
"""

import os
import time

from PyQt5.QtCore import QObject, Qt, QTimer
from PyQt5.QtWidgets import QWidget

from .debuglog import debug_print
from .git_overlay import _system_idle
from .paths import is_slow_path
from .shell_worker_host import ShellViewWorker

WARMUP_INTERVAL_MS = 15000
WARMUP_MAX_FOLDERS = 12
WARMUP_MAX_CANCELS = 3
WARMUP_BACKOFF_SECONDS = 30
_VIEW_SIZE = (1024, 768)


class ShellWarmup(QObject):
    def __init__(self, window):
        super().__init__(window)
        self._window = window
        self._timer = QTimer(self)
        self._timer.setInterval(WARMUP_INTERVAL_MS)
        self._timer.timeout.connect(self._tick)
        self._worker = None
        self._parent_view = None
        self._attempted = set()
        self._current = None
        self._cancels = {}
        self._pause_until = 0.0

    @property
    def running(self):
        return self._timer.isActive()

    def apply(self):
        """Follow the background_warmup setting; turning it off cancels work in progress."""
        if bool(self._window.config.get('background_warmup', False)):
            if not self._timer.isActive():
                self._timer.start()
        else:
            self.stop()

    def stop(self):
        self._timer.stop()
        self._finish(retry=True)
        if self._parent_view is not None:
            self._parent_view.deleteLater()
            self._parent_view = None

    @staticmethod
    def _key(path):
        return os.path.normcase(os.path.normpath(path))

    def candidates(self):
        """Folders of tabs never loaded since startup, nearest to the active tab first."""
        found = []
        for tabs, stack in self._window._all_groups():
            current = tabs.currentIndex()
            for index in range(stack.count()):
                pane = stack.widget(index)
                deferred = getattr(pane, '_deferred_nav', None)
                if deferred is None:
                    continue
                path, is_shell = deferred
                if (is_shell or not isinstance(path, str) or not os.path.isabs(path)
                        or path.startswith(('shell:', '::')) or is_slow_path(path)
                        or self._key(path) in self._attempted):
                    continue
                found.append((abs(index - current), index, path))
        found.sort()
        seen = set()
        ordered = []
        for _distance, _index, path in found:
            if self._key(path) not in seen:
                seen.add(self._key(path))
                ordered.append(path)
        return ordered

    def _tick(self):
        if (self._worker is not None or len(self._attempted) >= WARMUP_MAX_FOLDERS
                or time.monotonic() < self._pause_until
                or not self._window.isVisible() or not _system_idle()):
            return
        paths = self.candidates()
        if not paths:
            return
        path = paths[0]
        key = self._key(path)
        self._attempted.add(key)
        if self._parent_view is None:
            self._parent_view = QWidget()
            self._parent_view.setAttribute(Qt.WA_NativeWindow)
            self._parent_view.resize(*_VIEW_SIZE)
        worker = ShellViewWorker(self)
        worker.message_received.connect(self._on_message)
        worker.failed.connect(lambda _message: self._finish())
        worker.cancelled.connect(self._on_cancelled)
        self._worker = worker
        self._current = key
        try:
            started = worker.start(int(self._parent_view.winId()), *_VIEW_SIZE, path)
        except (OSError, RuntimeError, ValueError) as error:
            debug_print(f"[Warmup] Cannot start for {path}: {error}")
            self._finish()
            return
        if not started:
            self._finish(retry=True)
            return
        debug_print(f"[Warmup] Started: {path}")

    def _on_message(self, message):
        if message.get('event') == 'navigated':
            debug_print(f"[Warmup] Done: {message.get('url')}")
            self._finish()

    def _on_cancelled(self):
        """The user became active: retry this folder later, waiting longer each time and giving up after a few."""
        key = self._current
        if key is not None:
            count = self._cancels.get(key, 0) + 1
            self._cancels[key] = count
            self._pause_until = time.monotonic() + WARMUP_BACKOFF_SECONDS * 2 ** (count - 1)
            self._finish(retry=count < WARMUP_MAX_CANCELS)
            if count >= WARMUP_MAX_CANCELS:
                debug_print('[Warmup] Giving up on a folder after repeated interruptions')
        else:
            self._finish()

    def _finish(self, retry=False):
        worker, self._worker = self._worker, None
        key, self._current = self._current, None
        if retry and key is not None:
            self._attempted.discard(key)
        if worker is not None:
            worker.stop()
            worker.deleteLater()
