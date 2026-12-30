"""Live vertical screenshot capture and overlap-based stitching."""

from collections import Counter, defaultdict, deque
from itertools import chain

from PyQt5.QtCore import QPoint, QRect, Qt, QTimer, pyqtSignal
from PyQt5.QtGui import QColor, QImage, QPainter, QPixmap, QRegion
from PyQt5.QtWidgets import QFrame, QHBoxLayout, QLabel, QPushButton, QVBoxLayout, QWidget

from .debuglog import debug_print
from . import theme as _theme
from .i18n import tr


_INTERVAL_MS = 100
_MIN_OVERLAP = 32
_MAX_HEIGHT = 30000
_MAX_PIXELS = 40000000
_BORDER_COLOR = '#2f8cff'


def _row_signatures(image):
    # Compress across x only: every original y coordinate remains a match candidate.
    # Ignore the outer edges (e.g. a moving scrollbar) when searching for alignment.
    preview = image.scaled(160, image.height(), Qt.IgnoreAspectRatio, Qt.SmoothTransformation)
    preview = preview.convertToFormat(QImage.Format_RGB32)
    stride = preview.bytesPerLine()
    data = preview.constBits().asstring(preview.sizeInBytes())
    return tuple(data[start + 24:start + stride - 24] for start in range(0, len(data), stride))


def _row_positions(rows):
    positions = defaultdict(list)
    for y, row in enumerate(rows):
        positions[row].append(y)
    return positions


def _vertical_shift(previous, current):
    """Return the document offset of the new viewport, or None if not reliably aligned."""
    if previous == current:
        return 0
    height = len(previous)
    max_shift = height - max(_MIN_OVERLAP, height // 4)
    previous_positions, current_positions = _row_positions(previous), _row_positions(current)
    votes = Counter()
    # Common rows (blank space, repeated separators) must not determine a shift.
    for row, current_ys in current_positions.items():
        previous_ys = previous_positions.get(row, ())
        if 0 < len(previous_ys) <= 4 and len(current_ys) <= 4:
            for old_y in previous_ys:
                for new_y in current_ys:
                    shift = old_y - new_y
                    if abs(shift) <= max_shift:
                        votes[shift] += 1

    best_shift = None
    for shift, count in votes.most_common():
        if count < 4:
            break
        old_y, new_y = max(shift, 0), max(-shift, 0)
        overlap = height - abs(shift)
        matches = sum(a == b for a, b in zip(previous[old_y:old_y + overlap], current[new_y:new_y + overlap]))
        if matches * 10 >= overlap * 9:
            if best_shift is not None:
                return None  # Two plausible alignments in repeated content.
            best_shift = shift
    return best_shift


def _scrolling_bounds(previous, current):
    """Find fixed bands at the viewport edges by their stationary rows."""
    height = len(previous)
    top = 0
    while top < height and previous[top] == current[top]:
        top += 1
    bottom = height
    while bottom > top and previous[bottom - 1] == current[bottom - 1]:
        bottom -= 1
    # A couple of same-colored rows are not enough to identify a fixed bar.
    return (top if top >= 4 else 0, bottom if height - bottom >= 4 else height)


class _ScrollStitcher:
    def __init__(self):
        self.width = self.height = 0
        self._top = self._offset = self._bottom = 0
        self._rows = ()
        self._strips = deque()
        self._body_bounds = None
        self._header, self._footer = QImage(), QImage()

    def add(self, frame):
        """Track the live viewport; store only rows that extend the captured range."""
        width, height = frame.width(), frame.height()
        if height > _MAX_HEIGHT or width * height > _MAX_PIXELS:
            return 'limit'
        rows = _row_signatures(frame)
        if not self._strips:
            self.width, self.height = width, height
            self._bottom = height
            self._rows = rows
            self._strips.append(frame)
            return 'ready'

        if self._rows == rows:
            return 'ready'
        body_top, body_bottom = self._body_bounds or _scrolling_bounds(self._rows, rows)
        shift = _vertical_shift(self._rows[body_top:body_bottom], rows[body_top:body_bottom])
        if shift is None:
            return 'unmatched'
        if shift == 0:
            return 'ready'
        initial = self._body_bounds is None
        if initial:
            # Recover shared grid or blank rows if they move with the document as well.
            earlier, later = (self._rows, rows) if shift > 0 else (rows, self._rows)
            distance = abs(shift)
            while body_top > 0 and later[body_top - 1] == earlier[body_top - 1 + distance]:
                body_top -= 1
            while body_bottom < height and earlier[body_bottom] == later[body_bottom - distance]:
                body_bottom += 1

        body_height = body_bottom - body_top
        old_bottom = body_height if initial else self._bottom
        offset = self._offset + shift
        top, bottom = min(self._top, offset), max(old_bottom, offset + body_height)
        output_height = bottom - top + height - body_height
        if output_height > _MAX_HEIGHT or width * output_height > _MAX_PIXELS:
            return 'limit'
        if initial:
            first = self._strips.popleft()
            if body_top:
                self._header = first.copy(0, 0, width, body_top)
            if body_bottom < height:
                self._footer = first.copy(0, body_bottom, width, height - body_bottom)
            self._strips.append(first.copy(0, body_top, width, body_height))
            self._body_bounds = body_top, body_bottom
        if top < self._top:
            self._strips.appendleft(frame.copy(0, body_top, width, self._top - top))
        if bottom > old_bottom:
            self._strips.append(frame.copy(0, body_top + old_bottom - offset, width, bottom - old_bottom))
        self._offset, self._rows = offset, rows
        self._top, self._bottom, self.height = top, bottom, output_height
        return 'ready'

    def render(self):
        image = QImage(self.width, self.height, QImage.Format_RGB32)
        if image.isNull():
            return QPixmap()
        painter = QPainter(image)
        y = 0
        for strip in chain((self._header,), self._strips, (self._footer,)):
            if not strip.isNull():
                painter.drawImage(0, y, strip)
                y += strip.height()
        painter.end()
        return QPixmap.fromImage(image)


class _SelectionOutline(QWidget):
    def __init__(self, parent):
        super().__init__(parent, Qt.Tool | Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint
                         | Qt.WindowDoesNotAcceptFocus | Qt.WindowTransparentForInput | Qt.NoDropShadowWindowHint)
        self.setAttribute(Qt.WA_ShowWithoutActivating, True)
        self.setAttribute(Qt.WA_TransparentForMouseEvents, True)
        self.setAttribute(Qt.WA_TranslucentBackground, True)
        self.setAttribute(Qt.WA_QuitOnClose, False)
        self._border = QRegion()

    def set_selection(self, selection, screen_geometry):
        outer = selection.adjusted(-4, -4, 4, 4).intersected(screen_geometry)
        # Leave a gap for rounding at fractional screen scales so the border never enters the capture.
        inner = selection.adjusted(-1, -1, 1, 1).translated(-outer.topLeft())
        self.setGeometry(outer)
        self._border = QRegion(self.rect()).subtracted(QRegion(inner))

    def paintEvent(self, _event):
        painter = QPainter(self)
        painter.setClipRegion(self._border)
        painter.fillRect(self.rect(), QColor(_BORDER_COLOR))


class ScrollCapture(QFrame):
    exportRequested = pyqtSignal(str, QPixmap)
    cancelled = pyqtSignal()

    def __init__(self, parent, screen, source):
        super().__init__(parent, Qt.Tool | Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint
                         | Qt.WindowDoesNotAcceptFocus)
        self.setAttribute(Qt.WA_ShowWithoutActivating, True)
        self.setAttribute(Qt.WA_QuitOnClose, False)
        self.setWindowTitle(tr("长截图"))
        self.setObjectName('scrollCapturePanel')
        _theme.bind_style(self, "#scrollCapturePanel { background: @surface-card; border: 1px solid @focus-border;"
                          " border-radius: 12px; } QLabel { color: @fg; }"
                          " QPushButton { background: @palette-button; color: @fg; border: 1px solid @chrome-border;"
                          " border-radius: 8px; padding: 4px 10px; }"
                          " QPushButton:hover { background: @toolbar-hover-bg; }")
        self._screen, self._source = screen, QRect(source)
        self._geometry, self._dpr = screen.geometry(), screen.devicePixelRatio()
        self._outline = _SelectionOutline(self)
        self._stitcher = _ScrollStitcher()
        self._unmatched_frames = 0
        self._timer = QTimer(self)
        self._timer.timeout.connect(self._sample)
        self._messages = {
            'waiting': tr("正在获取首张画面…"),
            'ready': tr("在选区内缓慢上下滚动"),
            'unmatched': tr("暂未对齐：停一下，或小幅往回滚动"),
            'limit': tr("已达到长截图尺寸上限"),
            'unavailable': tr("无法抓取选区，屏幕可能已变更"),
            'render_error': tr("无法生成长图，内存可能不足"),
        }

        layout = QVBoxLayout(self)
        self._status = QLabel(self._messages['waiting'], self)
        self._status.setMinimumWidth(max(self._status.fontMetrics().horizontalAdvance(text)
                                         for text in self._messages.values()))
        layout.addWidget(self._status)
        self._size = QLabel('—', self)
        layout.addWidget(self._size)
        buttons = QHBoxLayout()
        self._export_buttons = []
        for action, text in (('copy', '复制'), ('save', '保存'), ('save_default', '默认保存')):
            button = QPushButton(tr(text), self)
            button.setEnabled(False)
            button.clicked.connect(lambda _checked, a=action: self._finish(a))
            self._export_buttons.append(button)
            buttons.addWidget(button)
        cancel = QPushButton(tr("取消"), self)
        cancel.clicked.connect(self.cancelled)
        buttons.addWidget(cancel)
        layout.addLayout(buttons)
        self.setFixedSize(self.sizeHint())

    def place_outside(self, bounds, selection):
        """Keep the live controls out of the selected pixels and the wheel's path."""
        width, height = self.width(), self.height()
        x = max(bounds.left(), min(selection.right() + 1 - width, bounds.right() + 1 - width))
        y = max(bounds.top(), min(selection.bottom() + 1 - height, bounds.bottom() + 1 - height))
        for point in (QPoint(x, selection.bottom() + 9), QPoint(x, selection.top() - height - 8),
                      QPoint(selection.right() + 9, y), QPoint(selection.left() - width - 8, y)):
            if bounds.contains(QRect(point.x(), point.y(), width, height)):
                self.move(point)
                self._outline.set_selection(selection, self._geometry)
                return True
        return False

    def resume(self):
        self.show()
        self._outline.show()
        self._timer.start(_INTERVAL_MS)

    def stop(self):
        self._timer.stop()
        self._outline.hide()
        self.hide()

    def _sample(self):
        image = QImage()
        try:
            if self._screen.geometry() == self._geometry and self._screen.devicePixelRatio() == self._dpr:
                shot = self._screen.grabWindow(0)
                if shot.rect().contains(self._source):
                    image = shot.copy(self._source).toImage()
        except RuntimeError as error:
            debug_print(f"[Screenshot] scroll capture failed: {error}")
        if image.isNull():
            self._status.setText(self._messages['unavailable'])
            self._timer.stop()
            self._outline.hide()
            return
        image.setDevicePixelRatio(1.0)
        status = self._stitcher.add(image)
        self._unmatched_frames = self._unmatched_frames + 1 if status == 'unmatched' else 0
        if status != 'unmatched' or self._unmatched_frames >= 3:
            self._status.setText(self._messages[status])
        if self._stitcher.height:
            self._size.setText(f"{self._stitcher.width} × {self._stitcher.height}")
            for button in self._export_buttons:
                button.setEnabled(True)

    def _finish(self, action):
        if self._timer.isActive():
            self._sample()
        result = self._stitcher.render()
        if result.isNull():
            self._status.setText(self._messages['render_error'])
            self._timer.stop()
            return
        self._timer.stop()
        self.exportRequested.emit(action, result)
