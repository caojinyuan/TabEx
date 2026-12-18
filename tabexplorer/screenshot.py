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
from .motion import fade_in
from .ocr import LANGUAGES, OcrWorker
from .screenshot_annotate import (  # noqa: F401  (re-exported for callers and tests)
    ACCENT, AnnotationMixin, MOSAIC_BLOCK, PALETTE, WIDTHS, _Item, _TextInput, _contrast, _paint_item, _polyline,
    _rect_between, _text_font,
)
from .screenshot_beautify import beautify_pixmap, normalize as normalize_beautify
from .screenshot_icons import make_icon
from .screenshot_toolbar import ACTIONS, PIN_ACTIONS, TOOLS, _Toolbar  # noqa: F401
from .scroll_capture import ScrollCapture


MIN_SELECTION = 2
HANDLE_NAMES = ('tl', 't', 'tr', 'r', 'br', 'b', 'bl', 'l')
HANDLE_CURSORS = {
    'tl': Qt.SizeFDiagCursor, 'br': Qt.SizeFDiagCursor, 'tr': Qt.SizeBDiagCursor, 'bl': Qt.SizeBDiagCursor,
    't': Qt.SizeVerCursor, 'b': Qt.SizeVerCursor, 'l': Qt.SizeHorCursor, 'r': Qt.SizeHorCursor,
}
SNAP_DISTANCE = 8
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


# ---------------------------------------------------------------- 叠加层

class ScreenshotOverlay(AnnotationMixin, QWidget):
    closed = pyqtSignal()

    def __init__(self, controller, screen, shot, windows):
        super().__init__(None, Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint | Qt.Tool)
        self._controller = controller
        self._screen = screen
        self._map = _ScreenMap(screen.geometry(), screen.devicePixelRatio())
        self._shot = shot
        self._image = shot.toImage()
        self._windows = windows
        self._sel = None
        self._drag_rect = None
        self._chain, self._chain_index, self._chain_kinds = [], 0, []
        self._mode = None
        self._handle = None
        self._press_pos = QPoint()
        self._orig = QRect()
        self._cursor_pos = QPoint(-1, -1)
        self._init_annotations()
        self._toolbar = None
        self._ratio = 0.0
        self._mods = Qt.NoModifier
        self._snap_lines = None
        self._snap_guides = []
        self._beautify = self._load_beautify()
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

    # -- 标注宿主钩子
    def _effect_source(self):
        return self._image, self._map.dpr

    def _on_history_changed(self):
        if self._toolbar is not None:
            self._toolbar.set_history(self.can_undo(), self.can_redo())

    def _on_item_selected(self, item):
        if self._toolbar is None:
            return
        if item is None:
            self._toolbar.set_selected_kind('')
        else:
            self._toolbar.set_selected_kind(item.kind, item.color, item.width)
        self._place_toolbar()

    def _load_beautify(self):
        getter = getattr(self._controller, 'beautify_options', None)
        try:
            return normalize_beautify(getter() if callable(getter) else None)
        except Exception as error:
            debug_print(f"[Screenshot] beautify options unavailable: {error}")
            return normalize_beautify(None)

    # -- 边缘吸附
    def _snap_targets(self):
        if self._snap_lines is None:
            xs, ys = {0, self.width()}, {0, self.height()}
            for _hwnd, rect in self._windows:
                widget_rect = self._map.rect_to_widget(rect)
                xs.update((widget_rect.left(), widget_rect.right() + 1))
                ys.update((widget_rect.top(), widget_rect.bottom() + 1))
            self._snap_lines = (sorted(xs), sorted(ys))
        return self._snap_lines

    def _snap_axis(self, value, lines):
        best, distance = None, SNAP_DISTANCE + 1
        for line in lines:
            gap = abs(line - value)
            if gap < distance:
                best, distance = line, gap
        return best if best is not None and distance <= SNAP_DISTANCE else None

    def _snap_enabled(self):
        return not (self._mods & Qt.AltModifier)

    def _snap_point(self, pos):
        self._snap_guides = []
        if not self._snap_enabled():
            return pos
        xs, ys = self._snap_targets()
        x, y = pos.x(), pos.y()
        snapped_x, snapped_y = self._snap_axis(x, xs), self._snap_axis(y, ys)
        if snapped_x is not None:
            x = snapped_x
            self._snap_guides.append(('v', x))
        if snapped_y is not None:
            y = snapped_y
            self._snap_guides.append(('h', y))
        return QPoint(x, y)

    def _snap_move(self, rect):
        self._snap_guides = []
        if not self._snap_enabled():
            return rect
        xs, ys = self._snap_targets()
        dx = dy = None
        for edge in (rect.left(), rect.right() + 1):
            line = self._snap_axis(edge, xs)
            if line is not None and (dx is None or abs(line - edge) < abs(dx)):
                dx = line - edge
        for edge in (rect.top(), rect.bottom() + 1):
            line = self._snap_axis(edge, ys)
            if line is not None and (dy is None or abs(line - edge) < abs(dy)):
                dy = line - edge
        moved = rect.translated(dx or 0, dy or 0)
        if dx is not None:
            edge = moved.left() if abs(moved.left() - rect.left() - dx) == 0 and self._snap_axis(rect.left(), xs) is not None \
                else moved.right() + 1
            self._snap_guides.append(('v', edge))
        if dy is not None:
            edge = moved.top() if self._snap_axis(rect.top(), ys) is not None else moved.bottom() + 1
            self._snap_guides.append(('h', edge))
        return moved

    # -- 比例与精确尺寸
    def _active_ratio(self, fallback=0.0):
        if self._ratio:
            return self._ratio
        if self._mods & Qt.ShiftModifier:
            return fallback or 1.0
        return 0.0

    @staticmethod
    def _fit_ratio(width, height, ratio, bounds_w, bounds_h):
        """在给定宽高内按比例缩小到不超过边界。"""
        width, height = max(1.0, width), max(1.0, width / ratio)
        scale = min(1.0, bounds_w / width, bounds_h / height)
        return max(1, round(width * scale)), max(1, round(height * scale))

    def _sync_geometry(self):
        if self._toolbar is None or self._sel is None:
            return
        source = self._source_rect()
        self._toolbar.set_geometry(source.x(), source.y(), source.width(), source.height(),
                                   self._shot.width(), self._shot.height())

    def _on_geometry_edited(self, x, y, width, height):
        if self._sel is None:
            return
        dpr = self._map.dpr
        current = self._source_rect()
        if self._ratio:
            if width != current.width():
                height = max(1, round(width / self._ratio))
            elif height != current.height():
                width = max(1, round(height * self._ratio))
        width, height = max(1, width), max(1, height)
        rect = QRect(round(x / dpr), round(y / dpr), max(1, round(width / dpr)), max(1, round(height / dpr)))
        bounds = self.rect()
        rect.setWidth(min(rect.width(), bounds.width()))
        rect.setHeight(min(rect.height(), bounds.height()))
        rect.moveLeft(max(0, min(rect.left(), bounds.width() - rect.width())))
        rect.moveTop(max(0, min(rect.top(), bounds.height() - rect.height())))
        self._sel = rect
        self._place_toolbar()
        self._sync_geometry()
        self.update()

    def _on_ratio(self, ratio):
        self._ratio = float(ratio or 0.0)
        if not self._ratio or self._sel is None:
            return
        bounds = self.rect()
        width, height = self._fit_ratio(self._sel.width(), self._sel.height(), self._ratio,
                                        bounds.width(), bounds.height())
        rect = QRect(self._sel.left(), self._sel.top(), width, height)
        rect.moveLeft(max(0, min(rect.left(), bounds.width() - width)))
        rect.moveTop(max(0, min(rect.top(), bounds.height() - height)))
        self._sel = rect
        self._place_toolbar()
        self._sync_geometry()
        self.update()

    def _on_beautify(self, options):
        self._beautify = normalize_beautify(options)
        setter = getattr(self._controller, 'set_beautify_options', None)
        if callable(setter):
            try:
                setter(dict(self._beautify))
            except Exception as error:
                debug_print(f"[Screenshot] beautify options not saved: {error}")

    def _constrain_drag(self, anchor, pos):
        """拖拽框选时按固定比例（或按住 Shift 的正方形）约束。"""
        ratio = self._active_ratio()
        if not ratio:
            return pos
        dx, dy = pos.x() - anchor.x(), pos.y() - anchor.y()
        width, height = abs(dx), abs(dy)
        if width / ratio >= height:
            height = width / ratio
        else:
            width = height * ratio
        bounds = self.rect()
        sign_x, sign_y = (1 if dx >= 0 else -1), (1 if dy >= 0 else -1)
        room_x = (bounds.width() - anchor.x()) if sign_x > 0 else anchor.x()
        room_y = (bounds.height() - anchor.y()) if sign_y > 0 else anchor.y()
        scale = min(1.0, room_x / max(width, 1), room_y / max(height, 1))
        return QPoint(round(anchor.x() + sign_x * width * scale), round(anchor.y() + sign_y * height * scale))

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
        self._sync_geometry()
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
            if self._tool:
                self.setCursor(Qt.CrossCursor)
            elif self._item_at(pos) is not None:
                self.setCursor(Qt.PointingHandCursor)
            else:
                self.setCursor(Qt.SizeAllCursor)
        else:
            self.setCursor(Qt.ArrowCursor if self._sel is not None else Qt.CrossCursor)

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
            if self._snap_guides:
                guide = QPen(QColor(255, 80, 120, 220), 1, Qt.DashLine)
                painter.setPen(guide)
                for orientation, value in self._snap_guides:
                    if orientation == 'v':
                        painter.drawLine(value, 0, value, self.height())
                    else:
                        painter.drawLine(0, value, self.width(), value)
                painter.setPen(QPen(ACCENT, 2))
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
        self._mods = event.modifiers()
        self.setFocus()
        if event.button() == Qt.RightButton:
            self._reset_or_close()
            return
        if event.button() != Qt.LeftButton:
            return
        if self._sel is None:
            self._press_pos, self._mode, self._drag_rect = self._snap_point(pos), 'select', None
            self._snap_guides = []
            return
        hit = self._hit_test(pos)
        if hit in HANDLE_CURSORS:
            self._finish_text(True)
            self._mode, self._handle, self._orig = 'resize', hit, QRect(self._sel)
        elif hit == 'move':
            if self._ann_press(pos):
                return
            self._mode, self._press_pos, self._orig = 'move', pos, QRect(self._sel)

    def mouseDoubleClickEvent(self, event):
        if event.button() == Qt.LeftButton and self._sel is not None and not self._tool \
                and self._sel.contains(event.pos()):
            item = self._item_at(event.pos())
            if item is not None and item.kind == 'text':
                self._edit_text_item(item)
            elif item is None:
                self._perform('copy')
        else:
            self.mousePressEvent(event)

    def mouseMoveEvent(self, event):
        pos = event.pos()
        self._mods = event.modifiers()
        self._cursor_pos = pos
        bounds = self.rect()
        if self._mode == 'select':
            if self._drag_rect is not None or (pos - self._press_pos).manhattanLength() > 4:
                end = self._constrain_drag(self._press_pos, self._snap_point(pos))
                self._drag_rect = _rect_between(self._press_pos, end).intersected(bounds)
        elif self._mode == 'move':
            moved = self._orig.translated(pos - self._press_pos)
            moved.moveLeft(max(0, min(moved.left(), bounds.width() - moved.width())))
            moved.moveTop(max(0, min(moved.top(), bounds.height() - moved.height())))
            self._sel = self._snap_move(moved)
            self._place_toolbar()
            self._sync_geometry()
        elif self._mode == 'resize':
            self._resize(pos)
            self._place_toolbar()
            self._sync_geometry()
        elif self._mode in ('draw', 'item-move', 'erase'):
            self._ann_move(pos)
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
        self._snap_guides = []
        if mode == 'select':
            candidate = self._drag_rect
            if candidate is None and self._chain:
                candidate = self._chain[self._chain_index]
            self._drag_rect = None
            if candidate is not None and candidate.width() >= MIN_SELECTION and candidate.height() >= MIN_SELECTION:
                self._sel = QRect(candidate)
                self._show_toolbar()
        elif mode in ('draw', 'item-move', 'erase'):
            self._ann_release(mode)
        elif mode in ('move', 'resize'):
            self._place_toolbar()
            self._sync_geometry()
        self.update()

    def wheelEvent(self, event):
        self._step_level(-1 if event.angleDelta().y() > 0 else 1)

    def _resize(self, pos):
        bounds = self.rect()
        pos = self._snap_point(pos)
        x = max(0, min(pos.x(), bounds.width()))
        y = max(0, min(pos.y(), bounds.height()))
        handle = self._handle
        ratio = self._active_ratio(self._orig.width() / max(1, self._orig.height()))
        if ratio:
            self._sel = self._resize_with_ratio(x, y, ratio)
            return
        rect = QRect(self._orig)
        if 'l' in handle:
            rect.setLeft(x)
        if 'r' in handle:
            rect.setRight(x - 1)
        if 't' in handle:
            rect.setTop(y)
        if 'b' in handle:
            rect.setBottom(y - 1)
        self._sel = rect.normalized()

    def _resize_with_ratio(self, x, y, ratio):
        bounds, orig, handle = self.rect(), self._orig, self._handle
        left, top, right, bottom = orig.left(), orig.top(), orig.right() + 1, orig.bottom() + 1
        if len(handle) == 2:
            anchor_x = right if 'l' in handle else left
            anchor_y = bottom if 't' in handle else top
            width, height = abs(x - anchor_x), abs(y - anchor_y)
            if width / ratio >= height:
                height = width / ratio
            else:
                width = height * ratio
            sign_x = -1 if 'l' in handle else 1
            sign_y = -1 if 't' in handle else 1
            room_x = anchor_x if sign_x < 0 else bounds.width() - anchor_x
            room_y = anchor_y if sign_y < 0 else bounds.height() - anchor_y
            scale = min(1.0, room_x / max(width, 1), room_y / max(height, 1))
            width, height = max(1, round(width * scale)), max(1, round(height * scale))
            new_x = anchor_x + sign_x * width
            new_y = anchor_y + sign_y * height
            return QRect(min(anchor_x, new_x), min(anchor_y, new_y), width, height)
        centre_x, centre_y = (left + right) / 2, (top + bottom) / 2
        if handle in ('l', 'r'):
            width = abs(x - (right if handle == 'l' else left))
            height = width / ratio
            width = min(width, bounds.width() - (0 if handle == 'l' else left) if handle == 'r' else right)
            half = min(centre_y, bounds.height() - centre_y)
            height = min(height, half * 2)
            width = max(1, round(height * ratio))
            height = max(1, round(height))
            new_left = right - width if handle == 'l' else left
            return QRect(new_left, round(centre_y - height / 2), width, height)
        height = abs(y - (bottom if handle == 't' else top))
        half = min(centre_x, bounds.width() - centre_x)
        width = min(height * ratio, half * 2)
        height = max(1, round(width / ratio))
        width = max(1, round(width))
        new_top = bottom - height if handle == 't' else top
        return QRect(round(centre_x - width / 2), new_top, width, height)

    # -- 键盘
    def keyReleaseEvent(self, event):
        self._mods = event.modifiers()
        super().keyReleaseEvent(event)

    def keyPressEvent(self, event):
        key, mods = event.key(), event.modifiers()
        self._mods = mods
        ctrl = bool(mods & Qt.ControlModifier)
        if key == Qt.Key_Escape:
            self.close()
        elif ctrl and key == Qt.Key_A:
            self._select_full()
        elif self._sel is None and key in (Qt.Key_Up, Qt.Key_Down):
            self._step_level(-1 if key == Qt.Key_Up else 1)
        elif self._sel is not None and self._mode is None and self._text_edit is None and self._ann_key(event):
            pass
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

    # -- 工具栏
    def _show_toolbar(self):
        if self._toolbar is None:
            self._toolbar = _Toolbar(self, self._color, self._width, beautify=self._beautify)
            self._toolbar.toolChanged.connect(self._on_tool)
            self._toolbar.colorChanged.connect(self._on_color)
            self._toolbar.widthChanged.connect(self._on_width)
            self._toolbar.actionTriggered.connect(self._perform)
            self._toolbar.geometryEdited.connect(self._on_geometry_edited)
            self._toolbar.ratioChanged.connect(self._on_ratio)
            self._toolbar.beautifyChanged.connect(self._on_beautify)
            self._toolbar.set_history(self.can_undo(), self.can_redo())
        self._toolbar.show()
        self._place_toolbar()
        self._sync_geometry()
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
        self._recolor_selected(color)

    def _on_width(self, width):
        self._width = width
        self._rewidth_selected(width)

    def _reset_or_close(self):
        if self._sel is None and self._drag_rect is None:
            self.close()
            return
        self._finish_text(False)
        self._sel, self._drag_rect, self._mode, self._draft = None, None, None, None
        self._selected = None
        self._items.clear()
        self._reset_history()
        self._tool = ''
        self._ratio = 0.0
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
            self._paint_items_for_output(painter)
            painter.end()
        return result

    def _perform(self, action):
        if action in ('geometry', 'beautify'):
            if action == 'geometry':
                self._sync_geometry()
            return
        if action == 'undo':
            self._undo()
            return
        if action == 'redo':
            self._redo()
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
        pixmap, margin = beautify_pixmap(pixmap, self._beautify)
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
            dpr = self._map.dpr
            pixmap.setDevicePixelRatio(dpr)
            origin = self._map.geometry.topLeft()
            offset = QPoint(round(margin / dpr), round(margin / dpr))
            self._controller.pin(pixmap, origin + self._sel.topLeft() - offset)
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

    def showEvent(self, event):
        super().showEvent(event)
        if not getattr(self, '_faded', False):
            self._faded = True
            self._fade = fade_in(self)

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
        self.list.setAccessibleName(tr("截图历史列表"))
        self.list.setMinimumWidth(270)
        self.list.setMaximumWidth(310)
        self.list.currentItemChanged.connect(self._selection_changed)
        self.list.itemDoubleClicked.connect(lambda _item: self.copy_selected())
        body.addWidget(self.list)

        self.preview = QLabel(self)
        self.preview.setAccessibleName(tr("截图预览"))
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

class PinWindow(AnnotationMixin, QWidget):
    """悬浮在桌面上的截图：左键拖动，滚轮缩放，Ctrl+滚轮调透明度，双击/Esc 关闭；右键菜单可进入标注模式。"""

    def __init__(self, pixmap, position):
        super().__init__(None, Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint | Qt.Tool)
        self._base = pixmap
        self._drag_offset = None
        self._mode = None
        self._editing = False
        self._toolbar = None
        self._init_annotations()
        self.setAttribute(Qt.WA_DeleteOnClose, True)
        self.setAttribute(Qt.WA_QuitOnClose, False)
        self.setFocusPolicy(Qt.StrongFocus)
        self.setAccessibleName(tr("贴图"))
        dpr = pixmap.devicePixelRatio() or 1.0
        self._logical = (pixmap.width() / dpr, pixmap.height() / dpr)
        self.resize(max(1, round(self._logical[0])), max(1, round(self._logical[1])))
        self.move(position)

    def showEvent(self, event):
        super().showEvent(event)
        if not getattr(self, '_faded', False):
            self._faded = True
            self._fade = fade_in(self, 110)

    # -- 标注宿主钩子
    def _effect_source(self):
        return self._base.toImage(), self._base.devicePixelRatio() or 1.0

    def _on_history_changed(self):
        if self._toolbar is not None:
            self._toolbar.set_history(self.can_undo(), self.can_redo())

    def _on_item_selected(self, item):
        if self._toolbar is None:
            return
        if item is None:
            self._toolbar.set_selected_kind('')
        else:
            self._toolbar.set_selected_kind(item.kind, item.color, item.width)
        self._place_toolbar()

    # -- 编辑模式
    @property
    def editing(self):
        return self._editing

    def begin_edit(self):
        if self._editing:
            return
        centre = self.geometry().center()
        self.resize(max(1, round(self._logical[0])), max(1, round(self._logical[1])))
        self.move(centre - QPoint(self.width() // 2, self.height() // 2))
        self._editing = True
        self._init_annotations()
        self._toolbar = _Toolbar(None, self._color, self._width, tools=TOOLS, actions=PIN_ACTIONS)
        self._toolbar.setWindowFlags(Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint | Qt.Tool)
        self._toolbar.setAttribute(Qt.WA_ShowWithoutActivating, True)
        self._toolbar.toolChanged.connect(self._on_tool)
        self._toolbar.colorChanged.connect(self._on_color)
        self._toolbar.widthChanged.connect(self._on_width)
        self._toolbar.actionTriggered.connect(self._perform)
        self._toolbar.show()
        self._place_toolbar()
        self.setCursor(Qt.ArrowCursor)
        self.setFocus()
        self.update()

    def end_edit(self, keep=True):
        if not self._editing:
            return
        self._finish_text(keep)
        if keep and self._items:
            self._base = self._render_edited()
        self._editing = False
        self._items.clear()
        self._draft = None
        self._selected = None
        self._tool = ''
        self._mode = None
        if self._toolbar is not None:
            self._toolbar.hide()
            self._toolbar.deleteLater()
            self._toolbar = None
        self.unsetCursor()
        self.update()

    def _render_edited(self):
        dpr = self._base.devicePixelRatio() or 1.0
        result = QPixmap(self._base)
        painter = QPainter(result)
        painter.scale(dpr, dpr)
        self._paint_items_for_output(painter)
        painter.end()
        result.setDevicePixelRatio(dpr)
        return result

    def _place_toolbar(self):
        bar = self._toolbar
        if bar is None:
            return
        bar.adjustSize()
        frame = self.frameGeometry()
        screen = QGuiApplication.screenAt(frame.center()) or QGuiApplication.primaryScreen()
        area = screen.availableGeometry()
        x = max(area.left(), min(frame.right() + 1 - bar.width(), area.right() + 1 - bar.width()))
        y = frame.bottom() + 8
        if y + bar.height() > area.bottom() + 1:
            y = frame.top() - bar.height() - 8
            if y < area.top():
                y = max(area.top(), frame.bottom() - bar.height() - 8)
        bar.move(x, y)
        bar.raise_()

    def _on_tool(self, name):
        self._finish_text(True)
        self._tool = name
        self._place_toolbar()

    def _on_color(self, color):
        self._color = color
        self._recolor_selected(color)

    def _on_width(self, width):
        self._width = width
        self._rewidth_selected(width)

    def _perform(self, action):
        if action == 'undo':
            self._undo()
        elif action == 'redo':
            self._redo()
        elif action == 'done':
            self.end_edit(True)
        elif action == 'copy':
            self._finish_text(True)
            self._copy()
        elif action == 'save':
            self._finish_text(True)
            save_pixmap_dialog(self._render_edited() if self._items else self._base)

    # -- 绘制与交互
    def paintEvent(self, _event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.SmoothPixmapTransform, True)
        painter.drawPixmap(self.rect(), self._base)
        if self._editing:
            self._paint_items(painter)
        painter.setPen(QPen(ACCENT, 1))
        painter.drawRect(self.rect().adjusted(0, 0, -1, -1))

    def mousePressEvent(self, event):
        if event.button() != Qt.LeftButton:
            return
        if self._editing:
            self.setFocus()
            if self._ann_press(event.pos()):
                return
        self._drag_offset = event.globalPos() - self.frameGeometry().topLeft()

    def mouseMoveEvent(self, event):
        if self._editing and self._mode in ('draw', 'item-move', 'erase'):
            self._ann_move(event.pos())
            self.update()
            return
        if self._drag_offset is not None and event.buttons() & Qt.LeftButton:
            self.move(event.globalPos() - self._drag_offset)
            if self._editing:
                self._place_toolbar()
        elif self._editing and not self._tool:
            self.setCursor(Qt.PointingHandCursor if self._item_at(event.pos()) is not None else Qt.ArrowCursor)

    def mouseReleaseEvent(self, _event):
        mode, self._mode = self._mode, None
        self._drag_offset = None
        if self._editing and mode in ('draw', 'item-move', 'erase'):
            self._ann_release(mode)
            self.update()

    def mouseDoubleClickEvent(self, event):
        if event.button() != Qt.LeftButton:
            return
        if self._editing:
            item = self._item_at(event.pos())
            if item is not None and item.kind == 'text':
                self._edit_text_item(item)
            return
        self.close()

    def wheelEvent(self, event):
        steps = event.angleDelta().y() / 120.0
        if event.modifiers() & Qt.ControlModifier:
            self.setWindowOpacity(max(0.1, min(1.0, self.windowOpacity() + 0.1 * steps)))
            return
        if self._editing:
            return
        zoom = max(0.1, min(8.0, (self.width() / self._logical[0]) * (1.1 ** steps)))
        centre = self.geometry().center()
        self.resize(max(8, round(self._logical[0] * zoom)), max(8, round(self._logical[1] * zoom)))
        self.move(centre - QPoint(self.width() // 2, self.height() // 2))

    def keyPressEvent(self, event):
        key, mods = event.key(), event.modifiers()
        if self._editing and self._text_edit is None:
            if key == Qt.Key_Escape:
                self.end_edit(True)
                return
            if self._ann_key(event):
                return
            if mods & Qt.ControlModifier and key == Qt.Key_S:
                self._perform('save')
                return
            if key in (Qt.Key_Return, Qt.Key_Enter):
                self._perform('copy')
                return
        if key == Qt.Key_Escape:
            self.close()
        elif key == Qt.Key_C and mods & Qt.ControlModifier:
            self._copy()
        else:
            super().keyPressEvent(event)

    def contextMenuEvent(self, event):
        menu = QMenu(self)
        if self._editing:
            menu.addAction(tr("完成标注"), lambda: self.end_edit(True))
            menu.addAction(tr("放弃标注"), lambda: self.end_edit(False))
        else:
            menu.addAction(tr("标注"), self.begin_edit)
        menu.addAction(tr("复制"), self._copy)
        menu.addAction(tr("保存..."), lambda: save_pixmap_dialog(self._base))
        menu.addSeparator()
        menu.addAction(tr("关闭"), self.close)
        exec_menu(menu, event.globalPos())

    def _copy(self):
        clean = QPixmap(self._render_edited() if self._editing and self._items else self._base)
        clean.setDevicePixelRatio(1.0)
        QApplication.clipboard().setPixmap(clean)

    def closeEvent(self, event):
        if self._toolbar is not None:
            self._toolbar.hide()
            self._toolbar.deleteLater()
            self._toolbar = None
        if self in _pins:
            _pins.remove(self)
        super().closeEvent(event)


def close_all_pins():
    for pin in list(_pins):
        pin.close()


class OcrDialog(QDialog):
    def showEvent(self, event):
        super().showEvent(event)
        if not getattr(self, '_faded', False):
            self._faded = True
            self._fade = fade_in(self)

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
        self.text.setAccessibleName(tr("识别到的文字"))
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

    def beautify_options(self):
        config = getattr(self.parent(), 'config', None)
        stored = config.get('screenshot_beautify') if isinstance(config, dict) else None
        return normalize_beautify(stored)

    def set_beautify_options(self, options):
        owner = self.parent()
        config = getattr(owner, 'config', None)
        if not isinstance(config, dict):
            return
        normalized = normalize_beautify(options)
        if config.get('screenshot_beautify') == normalized:
            return
        config['screenshot_beautify'] = normalized
        save = getattr(owner, 'save_config', None)
        if callable(save):
            save()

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
