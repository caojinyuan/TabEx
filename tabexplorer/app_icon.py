"""TabEx 应用图标：唯一的矢量绘制来源，运行时图标、icons/TabEx.ico 与 icons/TabEx.png 都由这里生成。

构图：深靛蓝到电光蓝的圆角方块底板，两层错落的文件夹（后层半透明，暗示多标签），
前层白色文件夹上叠一组「››」前进导航符号。

不同显示尺寸使用不同的「光学规格」，而不是把同一张大图缩小：
  大（>=48 px）  完整细节：高光、投影、双层文件夹、双箭头。
  中（28-40 px） 去掉投影与高光，箭头加粗，图形放大。
  小（<=24 px）  单个文件夹 + 单个粗箭头，底板几乎铺满，图形占底板约九成。
只依赖 QtGui，不需要 QApplication，因此构建脚本也能直接调用。
"""

import struct

from PyQt5.QtCore import QBuffer, QByteArray, QIODevice, QPointF, QRectF, Qt
from PyQt5.QtGui import (
    QColor, QIcon, QImage, QLinearGradient, QPainter, QPainterPath, QPen, QPixmap, QRadialGradient,
)

# Windows 在 100/125/150/175/200/250% 缩放下会请求 16/20/24/28/32/40/48/64 等尺寸，全部提供。
ICON_SIZES = (256, 128, 96, 64, 48, 40, 32, 28, 24, 20, 16)
PNG_SIZE = 512
_BASE = 256.0
_SUPERSAMPLE = 4


def _spec(size):
    """按显示尺寸返回绘制规格；坐标单位为 256 基准网格。"""
    if size >= 48:
        margin_px = max(1.0, size * 0.02)
        tier = 'large'
        scale, stroke, depth = 1.04, 17.0, 30.0
    elif size >= 28:
        margin_px = 1.0
        tier = 'medium'
        scale, stroke, depth = 1.16, 24.0, 32.0
    else:
        margin_px = 0.5
        tier = 'small'
        scale, stroke, depth = 1.12, 36.0, 38.0
    return {
        'tier': tier,
        'margin': margin_px * _BASE / size,
        'scale': scale,
        'stroke': stroke,
        'depth': depth,
    }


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


def _paint_background(painter, spec):
    margin = spec['margin']
    plate = QRectF(margin, margin, _BASE - 2 * margin, _BASE - 2 * margin)
    radius = plate.width() * 0.235
    gradient = QLinearGradient(plate.topLeft() + QPointF(plate.width() * 0.16, 0), plate.bottomRight())
    gradient.setColorAt(0.0, QColor('#6EA0FF'))
    gradient.setColorAt(0.48, QColor('#2F62F2'))
    gradient.setColorAt(1.0, QColor('#1A2BA6'))
    painter.setPen(Qt.NoPen)
    painter.setBrush(gradient)
    painter.drawRoundedRect(plate, radius, radius)
    if spec['tier'] != 'large':
        return
    glow = QRadialGradient(plate.topLeft() + QPointF(plate.width() * 0.32, plate.height() * 0.22), plate.width() * 0.78)
    glow.setColorAt(0.0, QColor(255, 255, 255, 84))
    glow.setColorAt(1.0, QColor(255, 255, 255, 0))
    painter.setBrush(glow)
    painter.drawRoundedRect(plate, radius, radius)
    painter.setBrush(Qt.NoBrush)
    painter.setPen(QPen(QColor(255, 255, 255, 46), 1.6))
    painter.drawRoundedRect(plate.adjusted(1.2, 1.2, -1.2, -1.2), radius - 1, radius - 1)


def _paint_mark(painter, spec):
    tier = spec['tier']
    painter.save()
    painter.translate(128, 128)
    painter.scale(spec['scale'], spec['scale'])
    painter.translate(-128 - 4, -128 - 8)
    ink = QColor('#2A57EA')
    painter.setPen(Qt.NoPen)

    if tier == 'small':
        folder = _folder_path(40, 62, 176, 140, 92, 30, 22)
        painter.setBrush(QColor('#FFFFFF'))
        painter.drawPath(folder)
        painter.setBrush(Qt.NoBrush)
        painter.setPen(QPen(ink, spec['stroke'], Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
        painter.drawPath(_chevron(128, 142, 30, spec['depth']))
        painter.restore()
        return

    back = _folder_path(70, 64, 150, 100, 84, 26, 18)
    front = _folder_path(44, 92, 168, 116, 84, 26, 20)
    painter.setBrush(QColor(255, 255, 255, 120 if tier == 'large' else 150))
    painter.drawPath(back)
    if tier == 'large':
        for step in range(5):
            painter.setBrush(QColor(8, 20, 90, 20))
            painter.drawPath(front.translated(0, 3 + step * 2.2))
    face = QLinearGradient(QPointF(0, 92), QPointF(0, 208))
    face.setColorAt(0.0, QColor('#FFFFFF'))
    face.setColorAt(1.0, QColor('#DCE7FF'))
    painter.setBrush(face)
    painter.drawPath(front)

    painter.setBrush(Qt.NoBrush)
    pen = QPen(ink, spec['stroke'], Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin)
    painter.setPen(pen)
    painter.drawPath(_chevron(113, 165, 24, spec['depth']))
    faded = QColor(ink)
    faded.setAlpha(104)
    pen.setColor(faded)
    painter.setPen(pen)
    painter.drawPath(_chevron(147, 165, 24, spec['depth']))
    painter.restore()


def render_icon_image(size):
    """以 4 倍超采样绘制并平滑缩小，得到指定边长的透明底 QImage。"""
    spec = _spec(size)
    big = size * _SUPERSAMPLE
    image = QImage(big, big, QImage.Format_ARGB32_Premultiplied)
    image.fill(Qt.transparent)
    painter = QPainter(image)
    painter.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform)
    painter.scale(big / _BASE, big / _BASE)
    _paint_background(painter, spec)
    _paint_mark(painter, spec)
    painter.end()
    return image.scaled(size, size, Qt.IgnoreAspectRatio, Qt.SmoothTransformation)


_ICON_CACHE = []


def build_app_icon():
    """多分辨率 QIcon，进程内只绘制一次，应用图标与窗口图标共用同一对象；需要 QApplication 已创建。"""
    if not _ICON_CACHE:
        icon = QIcon()
        for size in ICON_SIZES:
            icon.addPixmap(QPixmap.fromImage(render_icon_image(size)), QIcon.Normal)
        _ICON_CACHE.append(icon)
    return _ICON_CACHE[0]


def _png_bytes(image):
    data = QByteArray()
    buffer = QBuffer(data)
    buffer.open(QIODevice.WriteOnly)
    image.save(buffer, 'PNG')
    buffer.close()
    return bytes(data)


def _dib_bytes(image):
    """ICO 内的经典 32 位 BMP 帧（含全零 AND 掩码）：所有 Windows 版本、资源编辑器与打包工具都能读取。"""
    image = image.convertToFormat(QImage.Format_ARGB32)
    width, height = image.width(), image.height()
    pixels = image.constBits()
    pixels.setsize(image.byteCount())
    stride = width * 4
    raw = bytes(pixels)
    rows = [raw[row * stride:(row + 1) * stride] for row in range(height)]
    header = struct.pack('<IiiHHIIiiII', 40, width, height * 2, 1, 32, 0, stride * height, 0, 0, 0, 0)
    mask = bytes(((width + 31) // 32 * 4) * height)
    return header + b''.join(reversed(rows)) + mask


def _frame_bytes(size):
    image = render_icon_image(size)
    return _png_bytes(image) if size >= 256 else _dib_bytes(image)


def write_ico(path, sizes=ICON_SIZES):
    """写多尺寸 .ico：256 px 用 PNG 压缩（体积小），其余用经典 BMP 帧（兼容性最好），不依赖 Pillow。"""
    frames = [(size, _frame_bytes(size)) for size in sizes]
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


def write_png(path, size=PNG_SIZE):
    """单张高分辨率 PNG，用于文档、发布页和社交头像等非 Windows 图标场景。"""
    with open(path, 'wb') as handle:
        handle.write(_png_bytes(render_icon_image(size)))
    return path
