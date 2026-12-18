"""TabEx 应用图标：唯一的矢量绘制来源，运行时图标与 icons/TabEx.ico 都由这里生成。

构图：深靛蓝到电光蓝的圆角方块底板，两层错落的文件夹标签（后层半透明，暗示多标签），
前层白色文件夹上叠一组「››」前进导航符号。小尺寸自动简化为单个粗体「›」，保证 16px 仍可辨认。
只依赖 QtGui，不需要 QApplication，因此构建脚本也能直接调用。
"""

import struct

from PyQt5.QtCore import QBuffer, QByteArray, QIODevice, QPointF, QRectF, Qt
from PyQt5.QtGui import (
    QColor, QIcon, QImage, QLinearGradient, QPainter, QPainterPath, QPen, QPixmap, QRadialGradient,
)

ICON_SIZES = (256, 128, 64, 48, 32, 24, 20, 16)
_BASE = 256.0
_SUPERSAMPLE = 4
_DETAIL_MIN_SIZE = 32


def _folder_path(x, y, width, height, tab_width, tab_height, radius):
    """带顶部标签的文件夹轮廓：圆角标签与圆角主体的并集。"""
    tab = QPainterPath()
    tab.addRoundedRect(QRectF(x, y, tab_width, tab_height + radius * 2), radius * 0.8, radius * 0.8)
    body = QPainterPath()
    body.addRoundedRect(QRectF(x, y + tab_height, width, height - tab_height), radius, radius)
    return tab.united(body)


def _chevron(cx, cy, half_height, depth):
    path = QPainterPath()
    path.moveTo(cx - depth / 2, cy - half_height)
    path.lineTo(cx + depth / 2, cy)
    path.lineTo(cx - depth / 2, cy + half_height)
    return path


def _paint_background(painter, detail):
    plate = QRectF(6, 6, _BASE - 12, _BASE - 12)
    gradient = QLinearGradient(QPointF(40, 6), QPointF(216, 250))
    gradient.setColorAt(0.0, QColor('#6EA0FF'))
    gradient.setColorAt(0.48, QColor('#2F62F2'))
    gradient.setColorAt(1.0, QColor('#1A2BA6'))
    painter.setPen(Qt.NoPen)
    painter.setBrush(gradient)
    painter.drawRoundedRect(plate, 58, 58)
    if not detail:
        return
    glow = QRadialGradient(QPointF(78, 54), 190)
    glow.setColorAt(0.0, QColor(255, 255, 255, 84))
    glow.setColorAt(1.0, QColor(255, 255, 255, 0))
    painter.setBrush(glow)
    painter.drawRoundedRect(plate, 58, 58)
    painter.setBrush(Qt.NoBrush)
    painter.setPen(QPen(QColor(255, 255, 255, 46), 1.6))
    painter.drawRoundedRect(plate.adjusted(1.2, 1.2, -1.2, -1.2), 57, 57)


def _paint_mark(painter, detail):
    painter.save()
    painter.translate(-4, -8)
    back = _folder_path(70, 64, 150, 100, 84, 26, 18)
    front = _folder_path(44, 92, 168, 116, 84, 26, 20)
    painter.setPen(Qt.NoPen)

    painter.setBrush(QColor(255, 255, 255, 112 if detail else 140))
    painter.drawPath(back)

    if detail:
        for step in range(5):
            painter.setBrush(QColor(8, 20, 90, 20))
            painter.drawPath(front.translated(0, 3 + step * 2.2))
    face = QLinearGradient(QPointF(0, 92), QPointF(0, 208))
    face.setColorAt(0.0, QColor('#FFFFFF'))
    face.setColorAt(1.0, QColor('#DCE7FF'))
    painter.setBrush(face)
    painter.drawPath(front)

    ink = QColor('#2A57EA')
    if detail:
        painter.setBrush(Qt.NoBrush)
        pen = QPen(ink, 17, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin)
        painter.setPen(pen)
        painter.drawPath(_chevron(113, 165, 24, 30))
        faded = QColor(ink)
        faded.setAlpha(96)
        pen.setColor(faded)
        painter.setPen(pen)
        painter.drawPath(_chevron(147, 165, 24, 30))
    else:
        painter.setBrush(Qt.NoBrush)
        painter.setPen(QPen(ink, 30, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
        painter.drawPath(_chevron(128, 165, 26, 34))
    painter.restore()


def render_icon_image(size):
    """以 4 倍超采样绘制并平滑缩小，得到指定边长的透明底 QImage。"""
    big = size * _SUPERSAMPLE
    image = QImage(big, big, QImage.Format_ARGB32_Premultiplied)
    image.fill(Qt.transparent)
    painter = QPainter(image)
    painter.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform)
    painter.scale(big / _BASE, big / _BASE)
    detail = size >= _DETAIL_MIN_SIZE
    _paint_background(painter, detail)
    _paint_mark(painter, detail)
    painter.end()
    return image.scaled(size, size, Qt.IgnoreAspectRatio, Qt.SmoothTransformation)


def build_app_icon():
    """多分辨率 QIcon；需要 QApplication 已创建（QPixmap 的要求）。"""
    icon = QIcon()
    for size in ICON_SIZES:
        icon.addPixmap(QPixmap.fromImage(render_icon_image(size)), QIcon.Normal)
    return icon


def _png_bytes(image):
    data = QByteArray()
    buffer = QBuffer(data)
    buffer.open(QIODevice.WriteOnly)
    image.save(buffer, 'PNG')
    buffer.close()
    return bytes(data)


def write_ico(path, sizes=ICON_SIZES):
    """把各尺寸写成 PNG 压缩的 .ico（Vista 及以上均支持），不依赖 Pillow。"""
    frames = [(size, _png_bytes(render_icon_image(size))) for size in sizes]
    header = struct.pack('<HHH', 0, 1, len(frames))
    offset = len(header) + 16 * len(frames)
    directory, payload = b'', b''
    for size, png in frames:
        dimension = 0 if size >= 256 else size
        directory += struct.pack('<BBBBHHII', dimension, dimension, 0, 0, 1, 32, len(png), offset + len(payload))
        payload += png
    with open(path, 'wb') as handle:
        handle.write(header + directory + payload)
    return path
