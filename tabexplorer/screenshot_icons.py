"""截图工具栏使用的统一线宽矢量图标（运行时绘制，无需图片资源，随 DPI 缩放保持清晰）。"""

import math

from PyQt5.QtCore import QPointF, QRectF, Qt
from PyQt5.QtGui import QColor, QFont, QIcon, QPainter, QPainterPath, QPen, QPixmap, QPolygonF

GRID = 24.0
_SUPERSAMPLE = 3
_cache = {}


def _arrow_head(painter, tail, tip, length=5.5, spread=0.5):
    dx, dy = tip[0] - tail[0], tip[1] - tail[1]
    norm = math.hypot(dx, dy) or 1.0
    ux, uy = dx / norm, dy / norm
    for sign in (-1, 1):
        angle = spread * sign
        rx = ux * math.cos(angle) - uy * math.sin(angle)
        ry = ux * math.sin(angle) + uy * math.cos(angle)
        painter.drawLine(QPointF(*tip), QPointF(tip[0] - rx * length, tip[1] - ry * length))


def _lines(painter, *points):
    path = QPainterPath(QPointF(*points[0]))
    for point in points[1:]:
        path.lineTo(QPointF(*point))
    painter.drawPath(path)


def _draw_rect(p):
    p.drawRoundedRect(QRectF(4, 6, 16, 12), 1.6, 1.6)


def _draw_ellipse(p):
    p.drawEllipse(QRectF(4, 5, 16, 14))


def _draw_arrow(p):
    p.drawLine(QPointF(5, 19), QPointF(18, 6))
    _arrow_head(p, (5, 19), (18.5, 5.5), 7.0, 0.55)


def _draw_polyarrow(p):
    _lines(p, (4, 18), (10, 9), (15, 15), (19.5, 6.5))
    _arrow_head(p, (15, 15), (19.5, 6.5), 6.0, 0.55)


def _draw_line(p):
    p.drawLine(QPointF(5, 19), QPointF(19, 5))


def _draw_pen(p):
    path = QPainterPath(QPointF(4, 16))
    path.cubicTo(QPointF(7, 5), QPointF(11, 5), QPointF(12, 12))
    path.cubicTo(QPointF(13, 19), QPointF(16, 19), QPointF(20, 8))
    p.drawPath(path)


def _draw_highlight(p):
    p.drawPolygon(QPolygonF([QPointF(14, 3), QPointF(20, 9), QPointF(12, 17), QPointF(6, 11)]))
    _lines(p, (6, 11), (4, 18), (12, 17))
    p.save()
    p.setPen(Qt.NoPen)
    p.setBrush(QColor(255, 196, 0, 220))
    p.drawRoundedRect(QRectF(11, 19, 10, 2.4), 1, 1)
    p.restore()


def _draw_mosaic(p):
    size, gap = 3.6, 0.4
    for row in range(4):
        for column in range(4):
            rect = QRectF(4 + column * (size + gap), 4 + row * (size + gap), size, size)
            if (row + column) % 2 == 0:
                p.save()
                p.setBrush(p.pen().color())
                p.drawRect(rect)
                p.restore()
            else:
                p.drawRect(rect)


def _draw_blur(p):
    path = QPainterPath(QPointF(12, 3))
    path.cubicTo(QPointF(16, 8), QPointF(19, 11), QPointF(19, 15))
    path.cubicTo(QPointF(19, 19), QPointF(16, 21), QPointF(12, 21))
    path.cubicTo(QPointF(8, 21), QPointF(5, 19), QPointF(5, 15))
    path.cubicTo(QPointF(5, 11), QPointF(8, 8), QPointF(12, 3))
    p.drawPath(path)
    p.save()
    pen = QPen(p.pen())
    color = QColor(pen.color())
    color.setAlpha(120)
    pen.setColor(color)
    p.setPen(pen)
    _lines(p, (8.5, 15), (10, 17.5))
    p.restore()


def _draw_text(p):
    p.drawLine(QPointF(5, 6), QPointF(19, 6))
    p.drawLine(QPointF(12, 6), QPointF(12, 19))
    p.drawLine(QPointF(9, 19), QPointF(15, 19))


def _draw_number(p):
    p.drawEllipse(QRectF(3.5, 3.5, 17, 17))
    font = QFont('Segoe UI')
    font.setPixelSize(11)
    font.setBold(True)
    p.setFont(font)
    p.drawText(QRectF(3.5, 3.5, 17, 17), Qt.AlignCenter, '1')


def _draw_eraser(p):
    p.drawPolygon(QPolygonF([QPointF(4, 14), QPointF(13, 4), QPointF(20, 10), QPointF(11, 20)]))
    _lines(p, (8.5, 9), (16, 16))
    p.drawLine(QPointF(11, 20), QPointF(20, 20))


def _draw_undo(p):
    path = QPainterPath(QPointF(5, 10))
    path.cubicTo(QPointF(13, 6), QPointF(20, 9), QPointF(19.5, 16))
    p.drawPath(path)
    _lines(p, (9.5, 5.5), (4.5, 10), (9.5, 14.5))


def _draw_redo(p):
    p.save()
    p.translate(GRID, 0)
    p.scale(-1, 1)
    _draw_undo(p)
    p.restore()


def _draw_pin(p):
    p.drawPolygon(QPolygonF([QPointF(9, 3), QPointF(15, 3), QPointF(14, 10), QPointF(18, 14),
                             QPointF(6, 14), QPointF(10, 10)]))
    p.drawLine(QPointF(12, 14), QPointF(12, 21))


def _draw_save(p):
    p.drawRoundedRect(QRectF(4, 4, 16, 16), 2, 2)
    p.drawRect(QRectF(8, 4, 8, 6))
    p.drawRect(QRectF(7, 14, 10, 6))


def _draw_save_default(p):
    p.drawLine(QPointF(12, 4), QPointF(12, 14))
    _lines(p, (7.5, 9.5), (12, 14), (16.5, 9.5))
    _lines(p, (5, 15), (5, 20), (19, 20), (19, 15))


def _draw_scroll(p):
    p.drawLine(QPointF(12, 4), QPointF(12, 20))
    _lines(p, (8, 8), (12, 4), (16, 8))
    _lines(p, (8, 16), (12, 20), (16, 16))


def _draw_ocr(p):
    for corner in (((4, 9), (4, 4), (9, 4)), ((15, 4), (20, 4), (20, 9)),
                   ((20, 15), (20, 20), (15, 20)), ((9, 20), (4, 20), (4, 15))):
        _lines(p, *corner)
    p.drawLine(QPointF(9, 9), QPointF(15, 9))
    p.drawLine(QPointF(12, 9), QPointF(12, 16))


def _draw_history(p):
    p.drawRoundedRect(QRectF(4, 5, 16, 14), 2, 2)
    _lines(p, (4.5, 16), (9, 11), (13, 15), (16, 12.5), (19.5, 16))
    p.drawEllipse(QRectF(14, 7.5, 2.4, 2.4))


def _draw_cancel(p):
    p.drawLine(QPointF(6, 6), QPointF(18, 18))
    p.drawLine(QPointF(18, 6), QPointF(6, 18))


def _draw_copy(p):
    _lines(p, (5, 12.5), (10, 17.5), (19, 7))


def _draw_geometry(p):
    pen = QPen(p.pen())
    pen.setStyle(Qt.DashLine)
    p.save()
    p.setPen(pen)
    p.drawRect(QRectF(5.5, 5.5, 13, 13))
    p.restore()
    p.save()
    p.setBrush(p.pen().color())
    for x, y in ((5.5, 5.5), (18.5, 5.5), (5.5, 18.5), (18.5, 18.5)):
        p.drawRect(QRectF(x - 2, y - 2, 4, 4))
    p.restore()


def _draw_beautify(p):
    p.drawPolygon(QPolygonF([QPointF(12, 3), QPointF(14.2, 9.8), QPointF(21, 12), QPointF(14.2, 14.2),
                             QPointF(12, 21), QPointF(9.8, 14.2), QPointF(3, 12), QPointF(9.8, 9.8)]))


def _draw_chevron_left(p):
    _lines(p, (14.5, 5.5), (8, 12), (14.5, 18.5))


def _draw_chevron_right(p):
    _lines(p, (9.5, 5.5), (16, 12), (9.5, 18.5))


def _draw_open_external(p):
    _lines(p, (10, 5), (5, 5), (5, 19), (19, 19), (19, 14))
    _lines(p, (13, 4.5), (19.5, 4.5), (19.5, 11))
    p.drawLine(QPointF(19.5, 4.5), QPointF(11, 13))


def _draw_folder(p):
    path = QPainterPath(QPointF(3.5, 7))
    path.lineTo(QPointF(9.5, 7))
    path.lineTo(QPointF(11.5, 9.5))
    path.lineTo(QPointF(20.5, 9.5))
    path.lineTo(QPointF(20.5, 18.5))
    path.lineTo(QPointF(3.5, 18.5))
    path.closeSubpath()
    p.drawPath(path)


def _draw_copy_path(p):
    p.drawRoundedRect(QRectF(8.5, 8.5, 11, 11), 2, 2)
    _lines(p, (15.5, 8.5), (15.5, 5.5), (5.5, 5.5), (5.5, 15.5), (8.5, 15.5))


def _draw_warning(p):
    p.drawPolygon(QPolygonF([QPointF(12, 3.5), QPointF(21, 19.5), QPointF(3, 19.5)]))
    p.drawLine(QPointF(12, 9.5), QPointF(12, 14.5))
    p.save()
    p.setBrush(p.pen().color())
    p.drawEllipse(QRectF(11.1, 16.1, 1.8, 1.8))
    p.restore()


def _draw_empty(p):
    pen = QPen(p.pen())
    pen.setStyle(Qt.DashLine)
    p.save()
    p.setPen(pen)
    p.drawRoundedRect(QRectF(4, 5, 16, 14), 2, 2)
    p.restore()
    p.drawLine(QPointF(9, 12), QPointF(15, 12))


def _dot(radius):
    def draw(p):
        p.save()
        p.setBrush(p.pen().color())
        p.drawEllipse(QRectF(12 - radius, 12 - radius, radius * 2, radius * 2))
        p.restore()
    return draw


_DRAWERS = {
    'rect': _draw_rect, 'ellipse': _draw_ellipse, 'arrow': _draw_arrow, 'polyarrow': _draw_polyarrow,
    'line': _draw_line, 'pen': _draw_pen, 'highlight': _draw_highlight, 'mosaic': _draw_mosaic,
    'blur': _draw_blur, 'text': _draw_text, 'number': _draw_number, 'eraser': _draw_eraser,
    'undo': _draw_undo, 'redo': _draw_redo, 'pin': _draw_pin, 'save': _draw_save,
    'save_default': _draw_save_default, 'scroll': _draw_scroll, 'ocr': _draw_ocr, 'history': _draw_history,
    'cancel': _draw_cancel, 'copy': _draw_copy, 'geometry': _draw_geometry, 'beautify': _draw_beautify,
    'chevron_left': _draw_chevron_left, 'chevron_right': _draw_chevron_right,
    'open_external': _draw_open_external, 'folder': _draw_folder, 'copy_path': _draw_copy_path,
    'warning': _draw_warning, 'empty': _draw_empty,
    'dot_s': _dot(2.4), 'dot_m': _dot(4.0), 'dot_l': _dot(6.0),
}
NAMES = tuple(_DRAWERS)


def _render(name, color, size):
    pixmap = QPixmap(round(size * _SUPERSAMPLE), round(size * _SUPERSAMPLE))
    pixmap.fill(Qt.transparent)
    painter = QPainter(pixmap)
    painter.setRenderHint(QPainter.Antialiasing, True)
    painter.scale(pixmap.width() / GRID, pixmap.height() / GRID)
    pen = QPen(QColor(color), 1.7, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin)
    painter.setPen(pen)
    painter.setBrush(Qt.NoBrush)
    _DRAWERS[name](painter)
    painter.end()
    pixmap.setDevicePixelRatio(_SUPERSAMPLE)
    return pixmap


def make_icon(name, color='#202020', size=20, disabled_color='#b4b4b4'):
    """返回指定名称的图标；同名同色同尺寸会缓存。"""
    if name not in _DRAWERS:
        raise KeyError(name)
    key = (name, color, size, disabled_color)
    icon = _cache.get(key)
    if icon is None:
        icon = QIcon()
        icon.addPixmap(_render(name, color, size), QIcon.Normal)
        icon.addPixmap(_render(name, disabled_color, size), QIcon.Disabled)
        _cache[key] = icon
    return icon
