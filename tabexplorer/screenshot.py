"""屏幕截图：区域选择、标注、长截图、复制/保存/贴图与取色器。"""

import ctypes
import ctypes.wintypes as wt
import math
import os
import re
import time
import uuid
from datetime import datetime

from PyQt5.QtCore import (
    QAbstractNativeEventFilter, QObject, QPoint, QPointF, QRect, QRectF, QStandardPaths, Qt, QTimer, pyqtSignal,
)
from PyQt5.QtGui import (
    QColor, QCursor, QFont, QFontMetrics, QFontMetricsF, QGuiApplication, QIcon, QImage, QPainter, QPainterPath,
    QPainterPathStroker, QPen, QPixmap, QPolygonF,
)
from PyQt5.QtWidgets import (
    QApplication, QComboBox, QDialog, QDialogButtonBox, QFileDialog, QFrame, QHBoxLayout, QLabel, QLineEdit,
    QListWidget, QListWidgetItem, QMenu, QMessageBox, QPlainTextEdit, QPushButton, QToolButton, QVBoxLayout, QWidget,
)

from . import theme as _theme
from .debuglog import debug_print
from .i18n import tr
from .menus import exec_menu
from .ocr import LANGUAGES, OcrWorker
from .scroll_capture import ScrollCapture


MIN_SELECTION = 2
HANDLE_NAMES = ('tl', 't', 'tr', 'r', 'br', 'b', 'bl', 'l')
HANDLE_CURSORS = {
    'tl': Qt.SizeFDiagCursor, 'br': Qt.SizeFDiagCursor, 'tr': Qt.SizeBDiagCursor, 'bl': Qt.SizeBDiagCursor,
    't': Qt.SizeVerCursor, 'b': Qt.SizeVerCursor, 'l': Qt.SizeHorCursor, 'r': Qt.SizeHorCursor,
}
ACCENT = QColor('#2f8cff')
PALETTE = ('#FF3B30', '#FF9500', '#FFCC00', '#34C759', '#0A84FF', '#FFFFFF', '#000000')
WIDTHS = (2, 4, 6)
TOOLS = (
    ('rect', '▭', '矩形'), ('ellipse', '◯', '椭圆'), ('arrow', '↗', '箭头'), ('pen', '✎', '画笔'),
    ('mosaic', '▦', '马赛克'), ('text', 'A', '文字'), ('number', '①', '序号'),
)
ACTIONS = (
    ('undo', '↶', '撤销 (Ctrl+Z)'), ('pin', '📌', '贴图 (F3)'), ('save', '💾', '保存 (Ctrl+S)'),
    ('save_default', '📥', '默认保存并复制文件路径'),
    ('scroll', '↕', '长截图'),
    ('ocr', 'OCR', '离线文字识别 (Ctrl+T)'),
    ('history', '▤', '截图历史图库'), ('cancel', '✕', '取消 (Esc)'), ('copy', '✓', '复制到剪贴板 (Enter)'),
)
MOSAIC_BLOCK = 10
MAGNIFIER_GRID = 15
MAGNIFIER_ZOOM = 8
FAST_SWEEP_SPEED = 2.0  # 逻辑像素/毫秒：超过即视为快速划过
FAST_SWEEP_SAMPLE_MS = 12
FAST_SWEEP_SETTLE_MS = 180

_pins = []
_last_save_dir = ''


# ---------------------------------------------------------------- Win32 窗口枚举

def _top_level_windows():
    """自上而下（Z 序）返回 [(hwnd, QRect 物理像素)]，跳过隐藏、最小化、被 DWM 隐藏和点击穿透的窗口。"""
    if os.name != 'nt':
        return []
    user32, dwmapi = ctypes.windll.user32, ctypes.windll.dwmapi
    user32.EnumWindows.argtypes = (ctypes.c_void_p, wt.LPARAM)
    user32.GetClassNameW.argtypes = (wt.HWND, wt.LPWSTR, ctypes.c_int)
    skip_classes = {'Progman', 'WorkerW'}
    result = []

    @ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)
    def callback(hwnd, _lparam):
        try:
            if not user32.IsWindowVisible(hwnd) or user32.IsIconic(hwnd):
                return True
            cloaked = ctypes.c_int(0)
            if dwmapi.DwmGetWindowAttribute(hwnd, 14, ctypes.byref(cloaked), 4) == 0 and cloaked.value:
                return True
            ex_style = user32.GetWindowLongW(hwnd, -20)
            if ex_style & 0x20 and ex_style & 0x80000:  # WS_EX_TRANSPARENT + WS_EX_LAYERED：点击穿透的覆盖层
                return True
            buffer = ctypes.create_unicode_buffer(64)
            user32.GetClassNameW(hwnd, buffer, 64)
            if buffer.value in skip_classes:
                return True
            rect = wt.RECT()
            if dwmapi.DwmGetWindowAttribute(hwnd, 9, ctypes.byref(rect), ctypes.sizeof(rect)) != 0:
                if not user32.GetWindowRect(hwnd, ctypes.byref(rect)):
                    return True
            if rect.right - rect.left > 1 and rect.bottom - rect.top > 1:
                result.append((int(hwnd), QRect(rect.left, rect.top, rect.right - rect.left, rect.bottom - rect.top)))
        except Exception:
            pass
        return True

    user32.EnumWindows(callback, 0)
    return result


def _child_rects(hwnd, x, y):
    """从顶层窗口向下逐级查找包含物理坐标 (x, y) 的子控件，返回各级 QRect（不含顶层本身）。"""
    if os.name != 'nt':
        return []
    user32 = ctypes.windll.user32
    user32.ChildWindowFromPointEx.argtypes = (wt.HWND, wt.POINT, wt.UINT)
    user32.ChildWindowFromPointEx.restype = wt.HWND
    rects, current = [], hwnd
    for _ in range(8):
        point = wt.POINT(x, y)
        user32.ScreenToClient(wt.HWND(current), ctypes.byref(point))
        child = user32.ChildWindowFromPointEx(wt.HWND(current), point, 0x1 | 0x4)  # SKIPINVISIBLE | SKIPTRANSPARENT
        if not child or int(child) == current:
            break
        rect = wt.RECT()
        if not user32.GetWindowRect(wt.HWND(child), ctypes.byref(rect)):
            break
        rects.append(QRect(rect.left, rect.top, rect.right - rect.left, rect.bottom - rect.top))
        current = int(child)
    return rects


class _ScreenMap:
    """屏幕物理像素与叠加层逻辑坐标的换算；Qt5 中 QScreen 几何的左上角是原生物理坐标，尺寸是逻辑像素。"""

    def __init__(self, geometry, dpr):
        self.geometry = geometry
        self.dpr = dpr or 1.0

    def rect_to_widget(self, rect):
        gx, gy, dpr = self.geometry.x(), self.geometry.y(), self.dpr
        left, top = round((rect.left() - gx) / dpr), round((rect.top() - gy) / dpr)
        right, bottom = round((rect.right() + 1 - gx) / dpr), round((rect.bottom() + 1 - gy) / dpr)
        return QRect(left, top, max(1, right - left), max(1, bottom - top))

    def point_to_physical(self, point):
        return (round(self.geometry.x() + point.x() * self.dpr), round(self.geometry.y() + point.y() * self.dpr))


# ---------------------------------------------------------------- 标注

class _Item:
    def __init__(self, kind, color, width, point):
        self.kind = kind
        self.color = QColor(color)
        self.width = width
        self.p1 = QPointF(point)
        self.p2 = QPointF(point)
        self.points = [QPointF(point)]
        self.text = ''
        self.number = 0


def _rect_between(a, b):
    """两点之间的矩形，宽高等于坐标差（QRect(QPoint, QPoint) 会多算 1 像素）。"""
    return QRect(min(a.x(), b.x()), min(a.y(), b.y()), abs(a.x() - b.x()), abs(a.y() - b.y()))


def _contrast(color):
    return QColor('#000000') if color.lightness() > 170 else QColor('#FFFFFF')


def _text_pixels(width):
    return 10 + width * 3


def _text_font(width):
    font = QFont('Microsoft YaHei UI')
    font.setPixelSize(_text_pixels(width))
    return font


def _polyline(points):
    path = QPainterPath(points[0])
    for point in points[1:]:
        path.lineTo(point)
    if len(points) == 1:
        path.lineTo(QPointF(points[0].x() + 0.01, points[0].y()))
    return path


def _paint_arrow(painter, item):
    a, b = item.p1, item.p2
    dx, dy = b.x() - a.x(), b.y() - a.y()
    length = math.hypot(dx, dy)
    if length < 1:
        return
    ux, uy = dx / length, dy / length
    head = min(length, max(12.0, item.width * 4.5))
    half = head * 0.45
    base = QPointF(b.x() - ux * head, b.y() - uy * head)
    painter.setPen(QPen(item.color, item.width, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
    painter.drawLine(a, base)
    painter.setBrush(item.color)
    painter.drawPolygon(QPolygonF([b, QPointF(base.x() - uy * half, base.y() + ux * half),
                                   QPointF(base.x() + uy * half, base.y() - ux * half)]))


def _paint_item(painter, item, mosaic):
    """painter 使用叠加层逻辑坐标；最终输出时由调用方设置平移/缩放。"""
    painter.save()
    painter.setRenderHint(QPainter.Antialiasing, True)
    kind = item.kind
    if kind in ('rect', 'ellipse'):
        painter.setPen(QPen(item.color, item.width, Qt.SolidLine, Qt.SquareCap, Qt.MiterJoin))
        painter.setBrush(Qt.NoBrush)
        rect = QRectF(item.p1, item.p2).normalized()
        painter.drawRect(rect) if kind == 'rect' else painter.drawEllipse(rect)
    elif kind == 'arrow':
        _paint_arrow(painter, item)
    elif kind == 'pen':
        painter.setPen(QPen(item.color, item.width, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
        painter.setBrush(Qt.NoBrush)
        painter.drawPath(_polyline(item.points))
    elif kind == 'mosaic':
        if mosaic is not None:
            stroker = QPainterPathStroker()
            stroker.setWidth(item.width * 5 + 6)
            stroker.setCapStyle(Qt.RoundCap)
            stroker.setJoinStyle(Qt.RoundJoin)
            painter.setClipPath(stroker.createStroke(_polyline(item.points)), Qt.IntersectClip)
            painter.drawPixmap(0, 0, mosaic)
    elif kind == 'text':
        font = _text_font(item.width)
        painter.setFont(font)
        painter.setPen(item.color)
        painter.drawText(QPointF(item.p1.x(), item.p1.y() + QFontMetricsF(font).ascent()), item.text)
    elif kind == 'number':
        radius = 9 + item.width * 2
        painter.setPen(Qt.NoPen)
        painter.setBrush(item.color)
        painter.drawEllipse(item.p1, radius, radius)
        font = QFont('Segoe UI')
        font.setPixelSize(int(radius * 1.15))
        font.setBold(True)
        painter.setFont(font)
        painter.setPen(_contrast(item.color))
        painter.drawText(QRectF(item.p1.x() - radius, item.p1.y() - radius, radius * 2, radius * 2),
                         Qt.AlignCenter, str(item.number))
    painter.restore()


# ---------------------------------------------------------------- 工具栏

class _Toolbar(QFrame):
    toolChanged = pyqtSignal(str)
    colorChanged = pyqtSignal(QColor)
    widthChanged = pyqtSignal(int)
    actionTriggered = pyqtSignal(str)

    def __init__(self, parent, color, width):
        super().__init__(parent)
        self.setObjectName('screenshotToolbar')
        self.setAttribute(Qt.WA_NoMousePropagation, True)
        self.setCursor(Qt.ArrowCursor)
        self.setStyleSheet(
            "#screenshotToolbar { background: #ffffff; border: 1px solid #c8c8c8; border-radius: 4px; }"
            "QToolButton { border: 1px solid transparent; border-radius: 3px; color: #202020; font-size: 15px; "
            "font-family: 'Segoe UI Symbol', 'Segoe UI Emoji', 'Microsoft YaHei UI'; }"
            "QToolButton:hover { background: #e8f0fe; }"
            "QToolButton:checked { background: #cfe3ff; border-color: #2f8cff; }"
            "QToolButton:disabled { color: #b0b0b0; }")
        layout = QVBoxLayout(self)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(4)
        self._options = QWidget(self)
        options_layout = QHBoxLayout(self._options)
        options_layout.setContentsMargins(0, 0, 0, 0)
        options_layout.setSpacing(3)
        self._color_buttons, self._width_buttons, self._tool_buttons = [], [], {}
        for value in PALETTE:
            button = self._button('', '', checkable=True)
            button.setFixedSize(22, 22)
            button.setStyleSheet(f"QToolButton {{ background: {value}; border: 1px solid #909090; border-radius: 3px; }}"
                                 "QToolButton:checked { border: 2px solid #2f8cff; }")
            button.setChecked(value.lower() == color.name().lower())
            button.clicked.connect(lambda _checked, v=value: self._pick_color(v))
            self._color_buttons.append(button)
            options_layout.addWidget(button)
        options_layout.addSpacing(8)
        for size, value in zip((8, 12, 16), WIDTHS):
            button = self._button('●', '', checkable=True)
            button.setStyleSheet(f"QToolButton {{ font-size: {size}px; }}")
            button.setChecked(value == width)
            button.clicked.connect(lambda _checked, v=value: self._pick_width(v))
            self._width_buttons.append(button)
            options_layout.addWidget(button)
        options_layout.addStretch(1)
        layout.addWidget(self._options)
        row = QHBoxLayout()
        row.setSpacing(2)
        for name, glyph, label in TOOLS:
            button = self._button(glyph, label, checkable=True)
            button.clicked.connect(lambda checked, n=name: self._pick_tool(n, checked))
            self._tool_buttons[name] = button
            row.addWidget(button)
        row.addSpacing(8)
        self._action_buttons = {}
        for name, glyph, label in ACTIONS:
            button = self._button(glyph, label)
            if name == 'ocr':
                button.setFixedWidth(42)
            button.clicked.connect(lambda _checked, n=name: self.actionTriggered.emit(n))
            self._action_buttons[name] = button
            row.addWidget(button)
        self._action_buttons['undo'].setEnabled(False)
        layout.addLayout(row)
        self._options.setVisible(False)
        self.adjustSize()

    def _button(self, text, tooltip, checkable=False):
        button = QToolButton(self)
        button.setText(text)
        button.setToolTip(tr(tooltip) if tooltip else '')
        button.setCheckable(checkable)
        button.setFixedSize(30, 30)
        button.setFocusPolicy(Qt.NoFocus)
        return button

    def _pick_tool(self, name, checked):
        for other, button in self._tool_buttons.items():
            button.setChecked(checked and other == name)
        self._options.setVisible(checked)
        self.adjustSize()
        self.toolChanged.emit(name if checked else '')

    def _pick_color(self, value):
        for button, candidate in zip(self._color_buttons, PALETTE):
            button.setChecked(candidate == value)
        self.colorChanged.emit(QColor(value))

    def _pick_width(self, value):
        for button, candidate in zip(self._width_buttons, WIDTHS):
            button.setChecked(candidate == value)
        self.widthChanged.emit(value)

    def set_can_undo(self, enabled):
        self._action_buttons['undo'].setEnabled(enabled)


class _TextInput(QLineEdit):
    committed = pyqtSignal()
    cancelled = pyqtSignal()

    def keyPressEvent(self, event):
        if event.key() in (Qt.Key_Return, Qt.Key_Enter):
            self.committed.emit()
        elif event.key() == Qt.Key_Escape:
            self.cancelled.emit()
        else:
            super().keyPressEvent(event)

    def focusOutEvent(self, event):
        super().focusOutEvent(event)
        self.committed.emit()


# ---------------------------------------------------------------- 叠加层

class ScreenshotOverlay(QWidget):
    closed = pyqtSignal()

    def __init__(self, controller, screen, shot, windows):
        super().__init__(None, Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint | Qt.Tool)
        self._controller = controller
        self._screen = screen
        self._map = _ScreenMap(screen.geometry(), screen.devicePixelRatio())
        self._shot = shot
        self._image = shot.toImage()
        self._windows = windows
        self._mosaic = None
        self._sel = None
        self._drag_rect = None
        self._chain, self._chain_index, self._chain_kinds = [], 0, []
        self._mode = None
        self._handle = None
        self._press_pos = QPoint()
        self._orig = QRect()
        self._cursor_pos = QPoint(-1, -1)
        self._items = []
        self._draft = None
        self._tool = ''
        self._color = QColor(PALETTE[0])
        self._width = WIDTHS[1]
        self._toolbar = None
        self._text_edit = None
        self._scroll_capture = None
        self._hex_format = True
        self._flash = ''
        self._flash_timer = QTimer(self)
        self._flash_timer.setSingleShot(True)
        self._flash_timer.timeout.connect(self._clear_flash)
        self._fast_sweep = False
        self._speed_sample = None
        self._sweep_timer = QTimer(self)
        self._sweep_timer.setSingleShot(True)
        self._sweep_timer.timeout.connect(self._end_fast_sweep)
        self.setAttribute(Qt.WA_DeleteOnClose, True)
        self.setAttribute(Qt.WA_QuitOnClose, False)
        self.setWindowModality(Qt.ApplicationModal)
        self.setMouseTracking(True)
        self.setFocusPolicy(Qt.StrongFocus)
        self.setCursor(Qt.CrossCursor)
        self.setGeometry(self._map.geometry)

    def begin(self):
        self.show()
        self.setGeometry(self._map.geometry)
        self.raise_()
        self.activateWindow()
        self.setFocus()
        try:
            ctypes.windll.user32.SetForegroundWindow(wt.HWND(int(self.winId())))
        except Exception:
            pass
        self._cursor_pos = self.mapFromGlobal(QCursor.pos())
        self._update_hover()
        self.update()

    # -- 几何辅助
    def _display_rect(self):
        if self._sel is not None:
            return self._sel
        if self._drag_rect is not None:
            return self._drag_rect
        if self._chain:
            return self._chain[self._chain_index]
        return None

    def _update_hover(self):
        """层级链：整屏 → 顶层窗口 → 逐级子控件。默认自动高亮光标下最内层的控件；
        滚轮/方向键向外扩到窗口、整屏；快速划过时直接高亮整屏。"""
        x, y = self._map.point_to_physical(self._cursor_pos)
        window_chain = []
        for hwnd, rect in self._windows:
            if rect.contains(x, y):
                window_chain = [rect] + _child_rects(hwnd, x, y)
                break
        bounds = self.rect()
        levels = [(bounds, 'screen')]
        for depth, rect in enumerate(window_chain):
            widget_rect = self._map.rect_to_widget(rect).intersected(bounds)
            if widget_rect.isEmpty():
                continue
            if widget_rect != levels[-1][0]:
                levels.append((widget_rect, 'window' if depth == 0 else 'control'))
        self._chain = [rect for rect, _kind in levels]
        self._chain_kinds = [kind for _rect, kind in levels]
        self._chain_index = 0 if self._fast_sweep else len(levels) - 1

    def _track_speed(self, pos):
        now = time.monotonic()
        if self._speed_sample is None:
            self._speed_sample = (now, pos)
            return
        started, origin = self._speed_sample
        elapsed = (now - started) * 1000
        if elapsed < FAST_SWEEP_SAMPLE_MS:
            return
        distance = math.hypot(pos.x() - origin.x(), pos.y() - origin.y())
        self._speed_sample = (now, pos)
        if distance / elapsed >= FAST_SWEEP_SPEED:
            self._fast_sweep = True
            self._sweep_timer.start(FAST_SWEEP_SETTLE_MS)

    def _end_fast_sweep(self):
        self._fast_sweep = False
        self._speed_sample = None
        if self._sel is None and self._mode is None:
            self._update_hover()
            self.update()

    def _step_level(self, step):
        if self._sel is None and self._chain and self._mode is None:
            self._chain_index = max(0, min(len(self._chain) - 1, self._chain_index + step))
            self.update()

    def _select_full(self):
        if self._mode is not None:
            return
        self._finish_text(True)
        self._drag_rect = None
        self._sel = QRect(self.rect())
        self._show_toolbar()
        self.update()

    def _nudge(self, dx, dy):
        bounds = self.rect()
        moved = self._sel.translated(dx, dy)
        moved.moveLeft(max(0, min(moved.left(), bounds.width() - moved.width())))
        moved.moveTop(max(0, min(moved.top(), bounds.height() - moved.height())))
        self._sel = moved
        self._place_toolbar()
        self.update()

    def _handle_points(self):
        r = self._sel
        cx, cy = (r.left() + r.right() + 1) / 2, (r.top() + r.bottom() + 1) / 2
        left, top, right, bottom = r.left(), r.top(), r.right() + 1, r.bottom() + 1
        return {'tl': QPointF(left, top), 't': QPointF(cx, top), 'tr': QPointF(right, top), 'r': QPointF(right, cy),
                'br': QPointF(right, bottom), 'b': QPointF(cx, bottom), 'bl': QPointF(left, bottom),
                'l': QPointF(left, cy)}

    def _hit_test(self, pos):
        if self._sel is None:
            return None
        for name, point in self._handle_points().items():
            if abs(point.x() - pos.x()) <= 6 and abs(point.y() - pos.y()) <= 6:
                return name
        return 'move' if self._sel.contains(pos) else None

    def _update_cursor(self, pos):
        hit = self._hit_test(pos)
        if hit in HANDLE_CURSORS:
            self.setCursor(HANDLE_CURSORS[hit])
        elif hit == 'move':
            self.setCursor(Qt.CrossCursor if self._tool else Qt.SizeAllCursor)
        else:
            self.setCursor(Qt.ArrowCursor if self._sel is not None else Qt.CrossCursor)

    # -- 绘制
    def _mosaic_pixmap(self):
        if self._mosaic is None:
            width, height = self._image.width(), self._image.height()
            small = self._image.scaled(max(1, width // MOSAIC_BLOCK), max(1, height // MOSAIC_BLOCK),
                                       Qt.IgnoreAspectRatio, Qt.SmoothTransformation)
            pixmap = QPixmap.fromImage(small.scaled(width, height, Qt.IgnoreAspectRatio, Qt.FastTransformation))
            pixmap.setDevicePixelRatio(self._map.dpr)
            self._mosaic = pixmap
        return self._mosaic

    def _paint_items(self, painter):
        mosaic = self._mosaic_pixmap() if any(i.kind == 'mosaic' for i in self._items + ([self._draft] if self._draft else [])) else None
        for item in self._items:
            _paint_item(painter, item, mosaic)
        if self._draft is not None:
            _paint_item(painter, self._draft, mosaic)

    def paintEvent(self, _event):
        painter = QPainter(self)
        painter.drawPixmap(0, 0, self._shot)
        rect = self._display_rect()
        dim = QPainterPath()
        dim.addRect(QRectF(self.rect()))
        if rect is not None:
            hole = QPainterPath()
            hole.addRect(QRectF(rect))
            dim = dim.subtracted(hole)
        painter.fillPath(dim, QColor(0, 0, 0, 110))
        if rect is not None:
            painter.save()
            painter.setClipRect(rect)
            self._paint_items(painter)
            painter.restore()
            painter.setPen(QPen(ACCENT, 2))
            painter.setBrush(Qt.NoBrush)
            painter.drawRect(QRectF(rect).adjusted(-1, -1, 1, 1))
            hovering = self._sel is None and self._drag_rect is None and bool(self._chain)
            self._paint_size_label(painter, rect, self._chain_kinds[self._chain_index] if hovering and self._chain_kinds else '')
            if self._sel is not None:
                painter.setPen(QPen(ACCENT, 1))
                painter.setBrush(QColor('#ffffff'))
                for point in self._handle_points().values():
                    painter.drawRect(QRectF(point.x() - 3.5, point.y() - 3.5, 7, 7))
        if self._sel is None:
            self._paint_hint(painter)
            if self._mode in (None, 'select') and self._text_edit is None:
                self._paint_magnifier(painter)
        painter.end()

    def _paint_label(self, painter, text, origin):
        font = painter.font()
        font.setPixelSize(13)
        painter.setFont(font)
        metrics = QFontMetrics(font)
        box = QRect(origin.x(), origin.y(), metrics.horizontalAdvance(text) + 12, metrics.height() + 6)
        painter.setPen(Qt.NoPen)
        painter.setBrush(QColor(0, 0, 0, 190))
        painter.drawRoundedRect(box, 3, 3)
        painter.setPen(QColor('#ffffff'))
        painter.drawText(box, Qt.AlignCenter, text)

    def _paint_size_label(self, painter, rect, kind=''):
        dpr = self._map.dpr
        text = f"{round(rect.width() * dpr)} × {round(rect.height() * dpr)}"
        names = {'screen': tr("整屏"), 'window': tr("窗口"), 'control': tr("控件")}
        if kind in names:
            text = f"{names[kind]} · {text}"
        y = rect.top() - 28
        self._paint_label(painter, text, QPoint(max(0, rect.left()), y if y >= 0 else rect.top() + 4))

    def _paint_hint(self, painter):
        text = tr("拖拽框选 · 单击选中高亮区域 · 快速划过选整屏 · 滚轮/↑↓ 切换层级 · C 复制颜色 · Esc 退出")
        font = painter.font()
        font.setPixelSize(13)
        width = QFontMetrics(font).horizontalAdvance(text) + 12
        self._paint_label(painter, text, QPoint(max(0, (self.width() - width) // 2), 12))

    def _color_at(self, physical):
        if 0 <= physical[0] < self._image.width() and 0 <= physical[1] < self._image.height():
            return self._image.pixelColor(physical[0], physical[1])
        return None

    def _color_text(self, color):
        if color is None:
            return ''
        if self._hex_format:
            return color.name().upper()
        return f"RGB({color.red()}, {color.green()}, {color.blue()})"

    def _paint_magnifier(self, painter):
        pos = self._cursor_pos
        if pos.x() < 0 or not self.rect().contains(pos):
            return
        dpr = self._map.dpr
        px, py = round(pos.x() * dpr), round(pos.y() * dpr)
        size = MAGNIFIER_GRID * MAGNIFIER_ZOOM
        box_h = size + 62
        x = pos.x() + 22 if pos.x() + 22 + size <= self.width() else pos.x() - 22 - size
        y = pos.y() + 22 if pos.y() + 22 + box_h <= self.height() else pos.y() - 22 - box_h
        painter.save()
        painter.setRenderHint(QPainter.SmoothPixmapTransform, False)
        painter.setPen(Qt.NoPen)
        painter.setBrush(QColor(30, 30, 30, 230))
        painter.drawRect(QRect(x - 2, y - 2, size + 4, box_h + 4))
        half = MAGNIFIER_GRID // 2
        source = self._image.copy(px - half, py - half, MAGNIFIER_GRID, MAGNIFIER_GRID)
        painter.drawImage(QRect(x, y, size, size), source)
        painter.setPen(QPen(QColor(47, 140, 255, 200), 1))
        painter.setBrush(Qt.NoBrush)
        centre = half * MAGNIFIER_ZOOM
        painter.drawRect(QRect(x + centre, y + centre, MAGNIFIER_ZOOM, MAGNIFIER_ZOOM))
        color = self._color_at((px, py))
        painter.setPen(QColor('#ffffff'))
        font = painter.font()
        font.setPixelSize(12)
        painter.setFont(font)
        lines = [f"({px}, {py})", self._color_text(color),
                 self._flash or tr("C 复制颜色 · Shift 切换格式")]
        for index, line in enumerate(lines):
            painter.drawText(QRect(x + 4, y + size + 3 + index * 18, size - 8, 18), Qt.AlignVCenter, line)
        if color is not None:
            painter.setBrush(color)
            painter.setPen(QPen(QColor('#ffffff'), 1))
            painter.drawRect(QRect(x + size - 20, y + size + 24, 14, 14))
        painter.restore()

    # -- 鼠标
    def mousePressEvent(self, event):
        pos = event.pos()
        self.setFocus()
        if event.button() == Qt.RightButton:
            self._reset_or_close()
            return
        if event.button() != Qt.LeftButton:
            return
        if self._sel is None:
            self._press_pos, self._mode, self._drag_rect = pos, 'select', None
            return
        hit = self._hit_test(pos)
        if hit in HANDLE_CURSORS:
            self._mode, self._handle, self._orig = 'resize', hit, QRect(self._sel)
        elif hit == 'move':
            if self._tool:
                self._start_draw(pos)
            else:
                self._mode, self._press_pos, self._orig = 'move', pos, QRect(self._sel)

    def mouseDoubleClickEvent(self, event):
        if (event.button() == Qt.LeftButton and self._sel is not None and not self._tool
                and self._sel.contains(event.pos())):
            self._perform('copy')
        else:
            self.mousePressEvent(event)

    def mouseMoveEvent(self, event):
        pos = event.pos()
        self._cursor_pos = pos
        bounds = self.rect()
        if self._mode == 'select':
            if self._drag_rect is not None or (pos - self._press_pos).manhattanLength() > 4:
                self._drag_rect = _rect_between(self._press_pos, pos).intersected(bounds)
        elif self._mode == 'move':
            moved = self._orig.translated(pos - self._press_pos)
            moved.moveLeft(max(0, min(moved.left(), bounds.width() - moved.width())))
            moved.moveTop(max(0, min(moved.top(), bounds.height() - moved.height())))
            self._sel = moved
            self._place_toolbar()
        elif self._mode == 'resize':
            self._resize(pos)
            self._place_toolbar()
        elif self._mode == 'draw':
            self._extend_draft(pos)
        elif self._sel is None:
            self._track_speed(pos)
            self._update_hover()
        else:
            self._update_cursor(pos)
        self.update()

    def mouseReleaseEvent(self, event):
        if event.button() != Qt.LeftButton:
            return
        mode, self._mode = self._mode, None
        if mode == 'select':
            candidate = self._drag_rect
            if candidate is None and self._chain:
                candidate = self._chain[self._chain_index]
            self._drag_rect = None
            if candidate is not None and candidate.width() >= MIN_SELECTION and candidate.height() >= MIN_SELECTION:
                self._sel = QRect(candidate)
                self._show_toolbar()
        elif mode == 'draw':
            self._commit_draft()
        elif mode in ('move', 'resize'):
            self._place_toolbar()
        self.update()

    def wheelEvent(self, event):
        self._step_level(-1 if event.angleDelta().y() > 0 else 1)

    def _resize(self, pos):
        bounds = self.rect()
        x = max(0, min(pos.x(), bounds.width()))
        y = max(0, min(pos.y(), bounds.height()))
        rect = QRect(self._orig)
        if 'l' in self._handle:
            rect.setLeft(x)
        if 'r' in self._handle:
            rect.setRight(x - 1)
        if 't' in self._handle:
            rect.setTop(y)
        if 'b' in self._handle:
            rect.setBottom(y - 1)
        self._sel = rect.normalized()

    # -- 键盘
    def keyPressEvent(self, event):
        key, mods = event.key(), event.modifiers()
        ctrl = bool(mods & Qt.ControlModifier)
        if key == Qt.Key_Escape:
            self.close()
        elif ctrl and key == Qt.Key_A:
            self._select_full()
        elif self._sel is None and key in (Qt.Key_Up, Qt.Key_Down):
            self._step_level(-1 if key == Qt.Key_Up else 1)
        elif (self._sel is not None and self._mode is None and self._text_edit is None
              and key in (Qt.Key_Left, Qt.Key_Right, Qt.Key_Up, Qt.Key_Down)):
            step = 10 if mods & Qt.ShiftModifier else 1
            self._nudge({Qt.Key_Left: -step, Qt.Key_Right: step}.get(key, 0),
                        {Qt.Key_Up: -step, Qt.Key_Down: step}.get(key, 0))
        elif key in (Qt.Key_Return, Qt.Key_Enter) and self._sel is not None:
            self._perform('copy')
        elif ctrl and key == Qt.Key_Z:
            self._undo()
        elif ctrl and key == Qt.Key_C and self._sel is not None:
            self._perform('copy')
        elif ctrl and key == Qt.Key_S and self._sel is not None:
            self._perform('save')
        elif ctrl and key == Qt.Key_T and self._sel is not None:
            self._perform('ocr')
        elif key == Qt.Key_F3 and self._sel is not None:
            self._perform('pin')
        elif self._sel is None and key == Qt.Key_Shift:
            self._hex_format = not self._hex_format
            self.update()
        elif self._sel is None and key == Qt.Key_C and not ctrl:
            self._copy_color()
        else:
            super().keyPressEvent(event)

    def _copy_color(self):
        text = self._color_text(self._color_at(self._map.point_to_physical(self._cursor_pos)))
        if text:
            QApplication.clipboard().setText(text)
            self._flash = tr("已复制 {}").format(text)
            self._flash_timer.start(1500)
            self.update()

    def _clear_flash(self):
        self._flash = ''
        self.update()

    # -- 标注
    def _start_draw(self, pos):
        if self._tool == 'text':
            self._begin_text(pos)
            return
        item = _Item(self._tool, self._color, self._width, pos)
        if self._tool == 'number':
            item.number = 1 + sum(1 for other in self._items if other.kind == 'number')
            self._items.append(item)
            self._sync_undo()
            self.update()
            return
        self._draft, self._mode = item, 'draw'

    def _extend_draft(self, pos):
        draft = self._draft
        if draft is None:
            return
        draft.p2 = QPointF(pos)
        if draft.kind in ('pen', 'mosaic'):
            draft.points.append(QPointF(pos))

    def _commit_draft(self):
        draft, self._draft = self._draft, None
        if draft is None:
            return
        if draft.kind in ('rect', 'ellipse', 'arrow') and math.hypot(draft.p2.x() - draft.p1.x(),
                                                                       draft.p2.y() - draft.p1.y()) < 3:
            return
        self._items.append(draft)
        self._sync_undo()

    def _undo(self):
        if self._text_edit is not None:
            return
        if self._items:
            self._items.pop()
            self._sync_undo()
            self.update()

    def _sync_undo(self):
        if self._toolbar is not None:
            self._toolbar.set_can_undo(bool(self._items))

    def _begin_text(self, pos):
        self._finish_text(True)
        font = _text_font(self._width)
        edit = _TextInput(self)
        edit.setFont(font)
        edit.setFixedHeight(QFontMetrics(font).height() + 2)
        edit.setStyleSheet(f"QLineEdit {{ background: rgba(255,255,255,70); color: {self._color.name()}; "
                           f"border: 1px dashed {self._color.name()}; padding: 0px; margin: 0px; }}")
        edit.setFixedWidth(80)
        edit.move(pos)
        edit.textChanged.connect(lambda text, e=edit: e.setFixedWidth(
            min(max(80, QFontMetrics(e.font()).horizontalAdvance(text) + 14), max(80, self.width() - e.x()))))
        edit.committed.connect(lambda: self._finish_text(True))
        edit.cancelled.connect(lambda: self._finish_text(False))
        self._text_edit = edit
        edit.show()
        edit.setFocus()

    def _finish_text(self, commit):
        edit, self._text_edit = self._text_edit, None
        if edit is None:
            return
        text = edit.text().strip()
        if commit and text:
            item = _Item('text', self._color, self._width, edit.pos() + QPoint(2, 1))
            item.text = text
            item.color = QColor(self._color)
            self._items.append(item)
            self._sync_undo()
        edit.hide()
        edit.deleteLater()
        self.setFocus()
        self.update()

    # -- 工具栏
    def _show_toolbar(self):
        if self._toolbar is None:
            self._toolbar = _Toolbar(self, self._color, self._width)
            self._toolbar.toolChanged.connect(self._on_tool)
            self._toolbar.colorChanged.connect(self._on_color)
            self._toolbar.widthChanged.connect(self._on_width)
            self._toolbar.actionTriggered.connect(self._perform)
        self._toolbar.show()
        self._place_toolbar()
        self.setCursor(Qt.ArrowCursor)

    def _place_toolbar(self):
        bar, sel = self._toolbar, self._sel
        if bar is None or sel is None:
            return
        bar.adjustSize()
        x = max(0, min(sel.right() + 1 - bar.width(), self.width() - bar.width()))
        y = sel.bottom() + 8
        if y + bar.height() > self.height():
            y = sel.top() - bar.height() - 8
            if y < 0:
                y = max(0, sel.bottom() - bar.height() - 8)
        bar.move(x, y)
        bar.raise_()

    def _on_tool(self, name):
        self._finish_text(True)
        self._tool = name
        self._place_toolbar()
        self._update_cursor(self._cursor_pos)

    def _on_color(self, color):
        self._color = color

    def _on_width(self, width):
        self._width = width

    def _reset_or_close(self):
        if self._sel is None and self._drag_rect is None:
            self.close()
            return
        self._finish_text(False)
        self._sel, self._drag_rect, self._mode, self._draft = None, None, None, None
        self._items.clear()
        self._tool = ''
        if self._toolbar is not None:
            self._toolbar.hide()
            self._toolbar.deleteLater()
            self._toolbar = None
        self.setCursor(Qt.CrossCursor)
        self._update_hover()
        self.update()

    # -- 输出
    def _source_rect(self):
        dpr, sel = self._map.dpr, self._sel
        return QRect(round(sel.x() * dpr), round(sel.y() * dpr), round(sel.width() * dpr), round(sel.height() * dpr))

    def _start_scroll_capture(self):
        source = self._source_rect().intersected(self._shot.rect())
        if source.width() < 48 or source.height() < 96:
            self._controller.notify(tr("长截图选区太小，请扩大选区后重试"), 'warning')
            return
        try:
            bounds = self._screen.availableGeometry()
            same_screen = (self._screen.geometry() == self._map.geometry
                           and self._screen.devicePixelRatio() == self._map.dpr)
        except RuntimeError as error:
            debug_print(f"[Screenshot] scroll capture screen unavailable: {error}")
            same_screen = False
        if not same_screen:
            self._controller.notify(tr("无法抓取选区，屏幕可能已变更"), 'warning')
            return
        panel = ScrollCapture(self, self._screen, source)
        selection = self._sel.translated(self._map.geometry.topLeft())
        if not panel.place_outside(bounds, selection):
            panel.deleteLater()
            self._controller.notify(tr("请缩小选区，为长截图控制栏留出空间"), 'warning')
            return
        self._finish_text(True)
        panel.exportRequested.connect(self._export)
        panel.cancelled.connect(self._cancel_scroll_capture)
        self._scroll_capture = panel
        self.hide()
        panel.resume()

    def _cancel_scroll_capture(self):
        panel, self._scroll_capture = self._scroll_capture, None
        panel.stop()
        panel.deleteLater()
        self.show()
        self.activateWindow()
        self.setFocus()

    def render_result(self):
        """裁剪选区并烧录标注，返回物理像素的 QPixmap。"""
        self._finish_text(True)
        dpr, source = self._map.dpr, self._source_rect()
        result = self._shot.copy(source)
        result.setDevicePixelRatio(1.0)
        if self._items:
            painter = QPainter(result)
            painter.translate(-source.x(), -source.y())
            painter.scale(dpr, dpr)
            painter.setClipRect(QRectF(source.x() / dpr, source.y() / dpr, source.width() / dpr, source.height() / dpr))
            mosaic = self._mosaic_pixmap() if any(i.kind == 'mosaic' for i in self._items) else None
            for item in self._items:
                _paint_item(painter, item, mosaic)
            painter.end()
        return result

    def _perform(self, action):
        if action == 'undo':
            self._undo()
            return
        if action == 'history':
            self._controller.show_history(self)
            return
        if action == 'cancel':
            self.close()
            return
        if self._sel is None:
            return
        if action == 'scroll':
            self._start_scroll_capture()
            return
        self._export(action, self.render_result())

    def _export(self, action, pixmap):
        panel = self._scroll_capture
        if action == 'copy':
            self._remember(pixmap)
            QApplication.clipboard().setPixmap(pixmap)
            self._controller.notify(tr("截图已复制到剪贴板"))
            self.close()
        elif action == 'save':
            if panel is not None:
                panel.stop()
            else:
                self.hide()
            path = save_pixmap_dialog(pixmap)
            if path is None or (not path and panel is not None):
                if panel is not None:
                    panel.resume()
                    if path == '':
                        self._controller.notify(tr("长截图保存失败，请选择其他位置"), 'warning')
                else:
                    self.show()
                    self.activateWindow()
                    self.setFocus()
                return
            if path:
                self._remember(pixmap)
                self._controller.notify(tr("截图已保存：{}").format(path), 'info' if os.path.exists(path) else 'warning')
            self.close()
        elif action == 'save_default':
            path = self._remember(pixmap)
            if path:
                QApplication.clipboard().setText(path)
                self._controller.notify(tr("截图已保存，文件路径已复制：{}").format(path))
                self.close()
            elif panel is not None:
                panel.resume()
        elif action == 'pin':
            self._remember(pixmap)
            pixmap.setDevicePixelRatio(self._map.dpr)
            origin = self._map.geometry.topLeft()
            self._controller.pin(pixmap, origin + self._sel.topLeft())
            self.close()
        elif action == 'ocr':
            self._remember(pixmap)
            image = pixmap.toImage()
            self.close()
            self._controller.recognize(image)

    def _remember(self, pixmap):
        try:
            return self._controller.remember(pixmap)
        except OSError as error:
            debug_print(f"[Screenshot] history save failed: {error}")
            self._controller.notify(tr("截图历史保存失败：{}").format(error), 'warning')
            return None

    def closeEvent(self, event):
        if self._scroll_capture is not None:
            self._scroll_capture.stop()
        self._finish_text(False)
        super().closeEvent(event)
        self.closed.emit()


def save_pixmap_dialog(pixmap, parent=None):
    """弹出保存对话框；用户取消返回 None，写入失败返回空字符串，成功返回路径。"""
    global _last_save_dir
    directory = _last_save_dir or QStandardPaths.writableLocation(QStandardPaths.PicturesLocation) or os.path.expanduser('~')
    default = os.path.join(directory, datetime.now().strftime('TabEx_%Y%m%d_%H%M%S.png'))
    path, _selected = QFileDialog.getSaveFileName(
        parent, tr("保存截图"), default, "PNG (*.png);;JPEG (*.jpg *.jpeg);;BMP (*.bmp)")
    if not path:
        return None
    if not os.path.splitext(path)[1]:
        path += '.png'
    _last_save_dir = os.path.dirname(path)
    return path if pixmap.save(path) else ''


class ScreenshotHistoryStore:
    """持久保存已完成的截图。"""

    def __init__(self, directory=None, config=None):
        if directory is None:
            from .paths import get_app_config_path
            directory = get_app_config_path('screenshot_history')
        self.directory = os.path.abspath(directory)
        self.config = config if config is not None else {}

    def retention_days(self):
        days = self.config.get('screenshot_history_retention_days', 3)
        if type(days) is not int or not 0 <= days <= 36500:
            raise ValueError(tr("截图历史保存天数无效：{}").format(days))
        return days

    def cleanup(self):
        days = self.retention_days()
        if days == 0:
            return
        cutoff = time.time() - days * 86400
        try:
            children = os.scandir(self.directory)
        except FileNotFoundError:
            return
        with children:
            for child in children:
                if not re.fullmatch(r'TabEx_\d{8}_\d{6}_\d{6}_[0-9a-f]{8}\.png', child.name):
                    continue
                try:
                    if child.is_file(follow_symlinks=False) and child.stat(follow_symlinks=False).st_mtime < cutoff:
                        self.remove(child.path)
                except FileNotFoundError:
                    continue

    def add(self, pixmap):
        os.makedirs(self.directory, exist_ok=True)
        stamp = datetime.now().strftime('%Y%m%d_%H%M%S_%f')
        path = os.path.join(self.directory, f'TabEx_{stamp}_{uuid.uuid4().hex[:8]}.png')
        if not pixmap.save(path, 'PNG'):
            raise OSError(tr("无法保存截图历史：{}").format(path))
        return path

    def entries(self):
        os.makedirs(self.directory, exist_ok=True)
        entries = []
        with os.scandir(self.directory) as children:
            for child in children:
                if child.is_file() and child.name.lower().endswith('.png'):
                    try:
                        entries.append((child.path, child.stat().st_mtime))
                    except FileNotFoundError:
                        continue
        entries.sort(key=lambda entry: (entry[1], os.path.basename(entry[0])), reverse=True)
        return entries

    def remove(self, path):
        path = os.path.abspath(path)
        if (os.path.normcase(os.path.dirname(path)) != os.path.normcase(self.directory)
                or not path.lower().endswith('.png')):
            raise ValueError(tr("只能删除图库内的截图"))
        os.remove(path)


class ScreenshotHistoryDialog(QDialog):
    """截图历史浏览器：浏览、复制和手动删除截图。"""

    def __init__(self, store, parent=None):
        super().__init__(parent)
        self.store = store
        self.setWindowTitle(tr("截图历史图库"))
        self.resize(860, 560)
        _theme.bind_style(self, _theme.DIALOG_CSS)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(10)

        self.status = QLabel(self)
        self.status.setObjectName('tabexMutedLabel')
        layout.addWidget(self.status)
        body = QHBoxLayout()
        body.setSpacing(12)
        self.list = QListWidget(self)
        self.list.setMinimumWidth(270)
        self.list.setMaximumWidth(310)
        self.list.currentItemChanged.connect(self._selection_changed)
        self.list.itemDoubleClicked.connect(lambda _item: self.copy_selected())
        body.addWidget(self.list)

        self.preview = QLabel(self)
        self.preview.setObjectName('tabexCard')
        self.preview.setAlignment(Qt.AlignCenter)
        self.preview.setMinimumSize(400, 320)
        body.addWidget(self.preview, 1)
        layout.addLayout(body, 1)

        buttons = QHBoxLayout()
        buttons.setSpacing(8)
        self.previous_button = QPushButton(tr("上一张"), self)
        self.next_button = QPushButton(tr("下一张"), self)
        self.copy_button = QPushButton(tr("复制到剪贴板"), self)
        self.copy_button.setObjectName('tabexPrimaryBtn')
        self.copy_button.setDefault(True)
        self.delete_button = QPushButton(tr("删除"), self)
        self.delete_button.setObjectName('tabexDangerBtn')
        self.clear_button = QPushButton(tr("清空"), self)
        self.clear_button.setObjectName('tabexDangerBtn')
        self.close_button = QPushButton(tr("关闭"), self)
        self.previous_button.clicked.connect(lambda: self._move_selection(-1))
        self.next_button.clicked.connect(lambda: self._move_selection(1))
        self.copy_button.clicked.connect(self.copy_selected)
        self.delete_button.clicked.connect(self.delete_selected)
        self.clear_button.clicked.connect(self.clear_history)
        self.close_button.clicked.connect(self.reject)
        buttons.addWidget(self.previous_button)
        buttons.addWidget(self.next_button)
        buttons.addStretch(1)
        buttons.addWidget(self.copy_button)
        buttons.addWidget(self.delete_button)
        buttons.addWidget(self.clear_button)
        buttons.addWidget(self.close_button)
        layout.addLayout(buttons)
        self.refresh()

    def refresh(self):
        self.list.clear()
        try:
            entries = self.store.entries()
        except OSError as error:
            self.status.setText(tr("无法读取截图历史：{}").format(error))
            self._update_controls()
            return
        for path, modified in entries:
            label = datetime.fromtimestamp(modified).strftime('%Y-%m-%d %H:%M:%S')
            pixmap = QPixmap(path)
            item = QListWidgetItem(QIcon(pixmap.scaled(
                96, 64, Qt.KeepAspectRatio, Qt.SmoothTransformation)), label)
            item.setData(Qt.UserRole, path)
            item.setToolTip(path)
            self.list.addItem(item)
        if self.list.count():
            self.list.setCurrentRow(0)
            self.status.setText(tr("共 {} 张截图").format(self.list.count()))
        else:
            self.status.setText(tr("暂无截图历史"))
        self._update_controls()

    def _selection_changed(self, current, _previous):
        path = current.data(Qt.UserRole) if current is not None else ''
        pixmap = QPixmap(path) if path else QPixmap()
        if pixmap.isNull():
            self.preview.clear()
            self.preview.setToolTip('')
            if path:
                self.status.setText(tr("无法读取截图：{}").format(path))
        else:
            self.preview.setPixmap(pixmap.scaled(
                self.preview.size(), Qt.KeepAspectRatio, Qt.SmoothTransformation))
            self.preview.setToolTip(path)
        self._update_controls()

    def _update_controls(self):
        count = self.list.count()
        row = self.list.currentRow()
        self.previous_button.setEnabled(count > 1 and row > 0)
        self.next_button.setEnabled(count > 1 and 0 <= row < count - 1)
        self.copy_button.setEnabled(row >= 0)
        self.delete_button.setEnabled(row >= 0)
        self.clear_button.setEnabled(count > 0)

    def _move_selection(self, step):
        row = self.list.currentRow() + step
        if 0 <= row < self.list.count():
            self.list.setCurrentRow(row)

    def copy_selected(self):
        item = self.list.currentItem()
        if item is None:
            return
        path = item.data(Qt.UserRole)
        pixmap = QPixmap(path)
        if pixmap.isNull():
            self.status.setText(tr("无法读取截图：{}").format(path))
            return
        pixmap.setDevicePixelRatio(1.0)
        QApplication.clipboard().setPixmap(pixmap)
        self.status.setText(tr("历史截图已复制到剪贴板"))

    def delete_selected(self):
        item = self.list.currentItem()
        if item is None:
            return
        path = item.data(Qt.UserRole)
        if QMessageBox.question(
                self, tr("确认删除"),
                tr("删除这张历史截图？此操作不可撤销。\n{}").format(path),
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        row = self.list.currentRow()
        try:
            self.store.remove(path)
        except (OSError, ValueError) as error:
            debug_print(f"[Screenshot] history deletion failed: {error}")
            self.status.setText(tr("删除截图失败：{}").format(error))
            return
        self.refresh()
        if self.list.count():
            self.list.setCurrentRow(min(row, self.list.count() - 1))

    def clear_history(self):
        try:
            entries = self.store.entries()
        except OSError as error:
            debug_print(f"[Screenshot] history listing failed: {error}")
            self.status.setText(tr("无法读取截图历史：{}").format(error))
            return
        if not entries:
            return
        if QMessageBox.question(
                self, tr("确认清空"),
                tr("清空全部 {} 张历史截图？此操作不可撤销。").format(len(entries)),
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        try:
            for path, _modified in entries:
                self.store.remove(path)
        except (OSError, ValueError) as error:
            debug_print(f"[Screenshot] history clearing failed: {error}")
            self.refresh()
            self.status.setText(tr("清空截图历史失败：{}").format(error))
            return
        self.refresh()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        item = self.list.currentItem()
        if item is not None:
            self._selection_changed(item, None)


# ---------------------------------------------------------------- 贴图

class PinWindow(QWidget):
    """悬浮在桌面上的截图：左键拖动，滚轮缩放，Ctrl+滚轮调透明度，双击/Esc 关闭，右键菜单。"""

    def __init__(self, pixmap, position):
        super().__init__(None, Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint | Qt.Tool)
        self._base = pixmap
        self._drag_offset = None
        self.setAttribute(Qt.WA_DeleteOnClose, True)
        self.setAttribute(Qt.WA_QuitOnClose, False)
        self.setFocusPolicy(Qt.StrongFocus)
        dpr = pixmap.devicePixelRatio() or 1.0
        self._logical = (pixmap.width() / dpr, pixmap.height() / dpr)
        self.resize(max(1, round(self._logical[0])), max(1, round(self._logical[1])))
        self.move(position)

    def paintEvent(self, _event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.SmoothPixmapTransform, True)
        painter.drawPixmap(self.rect(), self._base)
        painter.setPen(QPen(ACCENT, 1))
        painter.drawRect(self.rect().adjusted(0, 0, -1, -1))

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self._drag_offset = event.globalPos() - self.frameGeometry().topLeft()

    def mouseMoveEvent(self, event):
        if self._drag_offset is not None and event.buttons() & Qt.LeftButton:
            self.move(event.globalPos() - self._drag_offset)

    def mouseReleaseEvent(self, _event):
        self._drag_offset = None

    def mouseDoubleClickEvent(self, event):
        if event.button() == Qt.LeftButton:
            self.close()

    def wheelEvent(self, event):
        steps = event.angleDelta().y() / 120.0
        if event.modifiers() & Qt.ControlModifier:
            self.setWindowOpacity(max(0.1, min(1.0, self.windowOpacity() + 0.1 * steps)))
            return
        zoom = max(0.1, min(8.0, (self.width() / self._logical[0]) * (1.1 ** steps)))
        centre = self.geometry().center()
        self.resize(max(8, round(self._logical[0] * zoom)), max(8, round(self._logical[1] * zoom)))
        self.move(centre - QPoint(self.width() // 2, self.height() // 2))

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Escape:
            self.close()
        elif event.key() == Qt.Key_C and event.modifiers() & Qt.ControlModifier:
            self._copy()
        else:
            super().keyPressEvent(event)

    def contextMenuEvent(self, event):
        menu = QMenu(self)
        menu.addAction(tr("复制"), self._copy)
        menu.addAction(tr("保存..."), lambda: save_pixmap_dialog(self._base))
        menu.addSeparator()
        menu.addAction(tr("关闭"), self.close)
        exec_menu(menu, event.globalPos())

    def _copy(self):
        clean = QPixmap(self._base)
        clean.setDevicePixelRatio(1.0)
        QApplication.clipboard().setPixmap(clean)

    def closeEvent(self, event):
        if self in _pins:
            _pins.remove(self)
        super().closeEvent(event)


def close_all_pins():
    for pin in list(_pins):
        pin.close()


class OcrDialog(QDialog):
    def __init__(self, image, parent=None):
        super().__init__(parent, Qt.Window | Qt.WindowStaysOnTopHint)
        self.setWindowTitle(tr("离线文字识别"))
        self.setAttribute(Qt.WA_QuitOnClose, False)
        self.resize(680, 460)
        _theme.bind_style(self, _theme.DIALOG_CSS)
        self._image = image.copy()
        self._worker = None
        self._closing = False
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(10)
        hint = QLabel(tr("使用 RapidOCR 本地模型，中英文自动识别，不上传截图。结果可编辑，复制前请核对。"), self)
        hint.setObjectName('tabexHintBanner')
        hint.setWordWrap(True)
        layout.addWidget(hint)
        controls = QHBoxLayout()
        controls.setSpacing(8)
        self.language = QComboBox(self)
        for code, label in LANGUAGES:
            self.language.addItem(tr(label), code)
        controls.addWidget(self.language)
        self.recognize_button = QPushButton(tr("重新识别"), self)
        self.recognize_button.clicked.connect(self.recognize)
        controls.addWidget(self.recognize_button)
        controls.addStretch()
        layout.addLayout(controls)
        self.status = QLabel(self)
        self.status.setObjectName('tabexMutedLabel')
        self.status.setWordWrap(True)
        self.status.setTextFormat(Qt.PlainText)
        layout.addWidget(self.status)
        self.text = QPlainTextEdit(self)
        layout.addWidget(self.text, 1)
        buttons = QHBoxLayout()
        buttons.setSpacing(8)
        buttons.addStretch()
        self.copy_button = QPushButton(tr("复制文字"), self)
        self.copy_button.setObjectName('tabexPrimaryBtn')
        self.copy_button.setDefault(True)
        self.copy_button.setEnabled(False)
        self.copy_button.clicked.connect(self.copy_text)
        self.text.textChanged.connect(
            lambda: self.copy_button.setEnabled(self._worker is None and bool(self.text.toPlainText().strip())))
        buttons.addWidget(self.copy_button)
        close_button = QPushButton(tr("关闭"), self)
        close_button.clicked.connect(self.reject)
        buttons.addWidget(close_button)
        layout.addLayout(buttons)
        QTimer.singleShot(0, self.recognize)

    def recognize(self):
        if self._worker is not None or self._closing:
            return
        self.text.clear()
        self.text.setReadOnly(True)
        self.status.setText(tr("正在本地识别…"))
        self.language.setEnabled(False)
        self.recognize_button.setEnabled(False)
        worker = OcrWorker(self._image, self.language.currentData(), self)
        self._worker = worker
        worker.completed.connect(self._completed)
        worker.finished.connect(self._finished)
        worker.start()

    def _completed(self, text, error):
        if self._closing:
            return
        self.text.setPlainText(text)
        self.status.setText(error or (tr("识别完成，可编辑或复制。") if text
                                     else tr("未识别到文字，请放大文字或重新截图。")))

    def _finished(self):
        self._worker.deleteLater()
        self._worker = None
        if self._closing:
            super().done(QDialog.Rejected)
            return
        self.text.setReadOnly(False)
        self.language.setEnabled(True)
        self.recognize_button.setEnabled(True)
        self.copy_button.setEnabled(bool(self.text.toPlainText().strip()))

    def copy_text(self):
        text = self.text.toPlainText()
        if self._worker is None and text.strip():
            QApplication.clipboard().setText(text)
            self.status.setText(tr("文字已复制到剪贴板"))

    def done(self, result):
        self._closing = True
        if self._worker is not None:
            self._worker.requestInterruption()
            self.hide()
        else:
            super().done(result)

    def shutdown(self):
        self._closing = True
        if self._worker is not None:
            self._worker.requestInterruption()
            self._worker.wait()
        self.hide()


# ---------------------------------------------------------------- 全局热键与入口

class _GlobalHotkey(QAbstractNativeEventFilter):
    """RegisterHotKey 全局热键；WM_HOTKEY 投递到注册线程（UI 线程）的消息队列。"""

    _next_id = 0x7E57

    def __init__(self, callback):
        super().__init__()
        self._callback = callback
        self._registered = False
        self._installed = False
        self._id = _GlobalHotkey._next_id
        _GlobalHotkey._next_id += 1

    def register(self, ctrl, shift, alt, vk):
        self.unregister()
        if os.name != 'nt' or not (ctrl or shift or alt):
            return False
        modifiers = 0x4000 | (0x2 if ctrl else 0) | (0x4 if shift else 0) | (0x1 if alt else 0)  # MOD_NOREPEAT
        if not ctypes.windll.user32.RegisterHotKey(None, self._id, modifiers, vk):
            debug_print(f"[Screenshot] RegisterHotKey failed err={ctypes.get_last_error() or ctypes.GetLastError()}")
            return False
        if not self._installed:
            QApplication.instance().installNativeEventFilter(self)
            self._installed = True
        self._registered = True
        return True

    def unregister(self):
        if self._registered:
            ctypes.windll.user32.UnregisterHotKey(None, self._id)
            self._registered = False

    def nativeEventFilter(self, event_type, message):
        if self._registered and bytes(event_type) == b'windows_generic_MSG':
            msg = wt.MSG.from_address(int(message))
            if msg.message == 0x0312 and msg.wParam == self._id:
                QTimer.singleShot(0, self._callback)
                return True, 0
        return False, 0


class ScreenshotController(QObject):
    """截图入口：抓取光标所在屏幕、管理叠加层与全局热键。同一时刻只允许一个截图会话。"""

    def __init__(self, notify=None, parent=None):
        super().__init__(parent)
        self._notify = notify
        self._overlay = None
        self._ocr_dialog = None
        self._pending = False
        self._history_store = ScreenshotHistoryStore(config=getattr(parent, 'config', None))
        self._history_cleanup_timer = QTimer(self)
        self._history_cleanup_timer.timeout.connect(self._cleanup_history)
        self._history_cleanup_timer.start(60 * 60 * 1000)
        QTimer.singleShot(0, self._cleanup_history)
        self._hotkey = _GlobalHotkey(self.start)

    def notify(self, message, level='info'):
        if self._notify is not None:
            self._notify(message, level)

    def apply_hotkey(self, parsed):
        """parsed 为 (ctrl, shift, alt, vk) 或 None；返回全局热键是否注册成功。"""
        if parsed is None:
            self._hotkey.unregister()
            return False
        ctrl, shift, alt, vk = parsed
        return self._hotkey.register(ctrl, shift, alt, vk)

    def is_active(self):
        return self._overlay is not None or self._pending

    def start(self, delay_ms=0):
        if self.is_active():
            return
        self._pending = True
        QTimer.singleShot(max(0, int(delay_ms)), self._start_now)

    def _start_now(self):
        try:
            screen = QGuiApplication.screenAt(QCursor.pos()) or QGuiApplication.primaryScreen()
            windows = _top_level_windows()
            shot = screen.grabWindow(0)
            if shot.isNull():
                self.notify(tr("截图失败：无法抓取屏幕"), 'warning')
                return
            overlay = ScreenshotOverlay(self, screen, shot, windows)
            overlay.closed.connect(self._on_closed)
            self._overlay = overlay
            overlay.begin()
        except Exception as exc:
            debug_print(f"[Screenshot] start failed: {exc}")
            self._overlay = None
            self.notify(tr("截图失败：{}").format(exc), 'warning')
        finally:
            self._pending = False

    def _on_closed(self):
        self._overlay = None

    def remember(self, pixmap):
        path = self._history_store.add(pixmap)
        self._cleanup_history()
        return path

    def _cleanup_history(self):
        try:
            self._history_store.cleanup()
        except (OSError, ValueError) as error:
            debug_print(f"[Screenshot] history cleanup failed: {error}")
            self.notify(tr("自动清理截图历史失败：{}").format(error), 'warning')

    def show_history(self, parent=None):
        self._cleanup_history()
        dialog = ScreenshotHistoryDialog(self._history_store, parent or self.parent())
        dialog.exec_()
        dialog.deleteLater()

    def pin(self, pixmap, position):
        window = PinWindow(pixmap, position)
        _pins.append(window)
        window.show()
        window.raise_()

    def recognize(self, image):
        owner = self.parent()
        config = getattr(owner, 'config', {})
        optional_components = config.get('optional_components', {}) if isinstance(config, dict) else {}
        if not isinstance(optional_components, dict) or not optional_components.get('ocr', False):
            if self._notify:
                self._notify(tr("请在“设置 → 工具集成”中启用离线 OCR。"), 'info')
            return
        from .optional_components import component_installed
        if not component_installed('ocr'):
            if self._notify:
                self._notify(tr("请先在“设置 → 工具集成”中安装离线 OCR 组件。"), 'warning')
            return
        if self._ocr_dialog is not None:
            self._ocr_dialog.shutdown()
            self._ocr_dialog.deleteLater()
        dialog = OcrDialog(image, self.parent())
        self._ocr_dialog = dialog
        dialog.finished.connect(self._on_ocr_closed)
        dialog.show()
        dialog.raise_()
        dialog.activateWindow()

    def _on_ocr_closed(self):
        dialog = self.sender()
        if self._ocr_dialog is dialog:
            self._ocr_dialog = None
        dialog.deleteLater()

    def shutdown(self):
        self._history_cleanup_timer.stop()
        self._hotkey.unregister()
        if self._overlay is not None:
            self._overlay.close()
        if self._ocr_dialog is not None:
            self._ocr_dialog.shutdown()
            self._ocr_dialog.deleteLater()
            self._ocr_dialog = None
        close_all_pins()
