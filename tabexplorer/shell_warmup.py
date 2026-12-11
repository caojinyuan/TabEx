"""Idle-time warm-up of deferred tabs using each tab's actual Shell view."""

import os

from PyQt5.QtCore import QObject, QTimer

from .debuglog import debug_print
from .git_overlay import _system_idle
from .paths import is_slow_path
from .shellview import _COMTYPES_AVAILABLE, IExplorerBrowserWidget
from .system import get_system_memory_status

# Retry deferred tabs at this cadence while the app is idle.
WARMUP_INTERVAL_MS = 3000
# Minimum available physical memory, in MiB.
WARMUP_MIN_AVAILABLE_MEMORY_MB = 1024
# Minimum fraction of total physical memory that must remain available.
WARMUP_MIN_AVAILABLE_MEMORY_RATIO = 0.15
# Cancel a navigation that has not completed within this interval.
WARMUP_NAVIGATION_TIMEOUT_MS = 30000


def _has_resource_headroom():
    """Check that the configured memory reserve is available for another Shell view.

    Returns:
        bool: Whether another hidden view can be started safely.
    """
    memory = get_system_memory_status()
    if memory is None:
        debug_print("[Warmup] Cannot determine system memory; deferring")
        return False
    used_mb, total_mb, _load_percent = memory
    available_mb = max(0.0, total_mb - used_mb)
    required_mb = max(
        WARMUP_MIN_AVAILABLE_MEMORY_MB,
        total_mb * WARMUP_MIN_AVAILABLE_MEMORY_RATIO,
    )
    if available_mb < required_mb:
        debug_print(
            f"[Warmup] Deferred for memory headroom: "
            f"{available_mb:.0f} MB available, {required_mb:.0f} MB required")
        return False
    return True


class ShellWarmup(QObject):
    def __init__(self, window):
        super().__init__(window)
        self._window = window
        self._timer = QTimer(self)
        self._timer.setInterval(WARMUP_INTERVAL_MS)
        self._timer.timeout.connect(self._tick)
        self._timeout = QTimer(self)
        self._timeout.setSingleShot(True)
        self._timeout.timeout.connect(self._on_timeout)
        self._attempted = set()
        self._current = None
        self._current_path = None
        self._explorer = None

    @property
    def running(self):
        return self._timer.isActive()

    def apply(self):
        """Follow the background_warmup setting; turning it off stops queued work."""
        if bool(self._window.config.get('background_warmup', False)):
            if not self._timer.isActive():
                self._timer.start()
        else:
            self.stop()

    def stop(self):
        self._timer.stop()
        self._finish()

    @staticmethod
    def _key(path):
        return os.path.normcase(os.path.normpath(path))

    def _candidate_entries(self):
        """Collect eligible deferred local paths nearest to an active tab first.

        Returns:
            list: Unique ``(path, pane)`` pairs for hidden local tabs.
        """
        found = []
        for tabs, stack in self._window._all_groups():
            current = tabs.currentIndex()
            for index in range(stack.count()):
                pane = stack.widget(index)
                deferred = getattr(pane, '_deferred_nav', None)
                if deferred is None or (callable(getattr(pane, 'isVisible', None)) and pane.isVisible()):
                    continue
                path, is_shell = deferred
                if (is_shell or not isinstance(path, str) or not os.path.isabs(path)
                        or path.startswith(('shell:', '::')) or is_slow_path(path)
                        or self._key(path) in self._attempted):
                    continue
                found.append((abs(index - current), index, path, pane))
        found.sort(key=lambda item: (item[0], item[1]))
        seen = set()
        ordered = []
        for _distance, _index, path, pane in found:
            key = self._key(path)
            if key not in seen:
                seen.add(key)
                ordered.append((path, pane))
        return ordered

    def candidates(self):
        """Return deferred local folders nearest to the active tab first."""
        return [path for path, _pane in self._candidate_entries()]

    @staticmethod
    def _prepare_pane_geometry(pane):
        """Size a hidden pane from its container before browser creation.

        Args:
            pane: The deferred tab pane whose Shell view will be warmed.

        Returns:
            None.
        """
        parent_getter = getattr(pane, 'parentWidget', None)
        if not callable(parent_getter):
            return
        container = parent_getter()
        if container is None:
            return
        rect = container.contentsRect()
        if rect.width() <= 0 or rect.height() <= 0:
            return
        pane.setGeometry(rect)
        layout = pane.layout()
        if layout is not None:
            layout.setGeometry(pane.contentsRect())
            layout.activate()

    def _tick(self):
        """Start one eligible deferred view when the app and system have spare capacity.

        Returns:
            None.
        """
        if (not _COMTYPES_AVAILABLE or self._explorer is not None
                or not self._window.isVisible()):
            return
        entries = self._candidate_entries()
        if not entries or not _system_idle() or not _has_resource_headroom():
            return
        self._start_warmup(*entries[0])

    def _start_warmup(self, path, pane):
        """Prepare a pane and start its hidden Shell navigation.

        Args:
            path: Absolute local folder path to warm.
            pane: Hidden tab pane that owns the Shell view.

        Returns:
            None.
        """
        key = self._key(path)
        self._attempted.add(key)
        try:
            if not os.path.isdir(path):
                debug_print(f"[Warmup] Skipped missing folder: {path}")
                return
            pane.navigate_to(path, add_to_history=False, skip_async_check=True)
            self._prepare_pane_geometry(pane)
            explorer = getattr(pane, 'explorer', None)
            if not isinstance(explorer, IExplorerBrowserWidget):
                debug_print(f"[Warmup] Skipped unsupported Shell view: {path}")
                return
            self._watch_warmup(path, key, explorer)
            if not explorer.warmup_pending_navigation(path):
                debug_print(f"[Warmup] Could not initialize tab view: {path}")
                self._finish()
                return
            if self._explorer is explorer:
                debug_print(f"[Warmup] Started actual tab view: {path}")
        except (OSError, RuntimeError, ValueError) as error:
            debug_print(f"[Warmup] Failed to start actual tab view for {path}: {error}")
            self._finish()

    def _watch_warmup(self, path, key, explorer):
        """Track navigation and connect its completion, failure, and timeout handlers.

        Args:
            path: Folder path currently being warmed.
            key: Normalized path key used to match the active attempt.
            explorer: Shell view performing the navigation.

        Returns:
            None.
        """
        self._current = key
        self._current_path = path
        self._explorer = explorer
        explorer.NavigateComplete2.connect(self._on_navigation_complete)
        explorer.navigationFailed.connect(self._on_navigation_failed)
        self._timeout.start(WARMUP_NAVIGATION_TIMEOUT_MS)

    def _on_navigation_complete(self, _dispatch, url):
        """Finish the attempt only when its target path has actually loaded.

        Args:
            _dispatch: Shell dispatch object supplied by the navigation event.
            url: URL reported by the Shell view.

        Returns:
            None.
        """
        explorer = self._explorer
        if explorer is None or self._current_path is None:
            return
        try:
            path = explorer._url_to_path(str(url))
        except (AttributeError, RuntimeError, TypeError, ValueError):
            return
        if path and self._key(path) == self._current:
            debug_print(f"[Warmup] Completed actual tab view: {path}")
            self._finish()

    def _on_navigation_failed(self, path, _hresult=0):
        """Release the active attempt when Shell reports navigation failure.

        Args:
            path: Folder path whose navigation failed.
            _hresult: Optional Shell failure code.

        Returns:
            None.
        """
        if self._current is not None and self._key(path) == self._current:
            debug_print(f"[Warmup] Actual tab view navigation failed: {path}")
            self._finish()

    def _on_timeout(self):
        """Stop monitoring a stalled attempt without restarting its Shell navigation.

        Returns:
            None.
        """
        path = self._current_path
        explorer = self._explorer
        if path and explorer is not None:
            debug_print(f"[Warmup] Timed out actual tab view: {path}")
        self._finish()

    def _finish(self):
        """Stop monitoring and disconnect handlers, leaving Shell navigation intact.

        Returns:
            None.
        """
        self._timeout.stop()
        explorer, self._explorer = self._explorer, None
        self._current_path = None
        self._current = None
        if explorer is None:
            return
        for signal_name, slot in (
                ('NavigateComplete2', self._on_navigation_complete),
                ('navigationFailed', self._on_navigation_failed)):
            try:
                getattr(explorer, signal_name).disconnect(slot)
            except (TypeError, RuntimeError):
                pass
