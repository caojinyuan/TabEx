"""截图输出美化：留白、圆角、描边与柔和阴影（作用于物理像素图，不改动原图）。"""

from PyQt5.QtCore import QRectF, Qt
from PyQt5.QtGui import QColor, QImage, QPainter, QPainterPath, QPen, QPixmap

DEFAULTS = {'enabled': False, 'padding': True, 'round': True, 'shadow': True, 'border': False}
OPTION_ORDER = ('padding', 'round', 'shadow', 'border')
PADDING = 36
RADIUS = 12
SHADOW_OFFSET = 6
SHADOW_ALPHA = 110
BORDER_COLOR = QColor(0, 0, 0, 46)


def normalize(options):
    merged = dict(DEFAULTS)
    if isinstance(options, dict):
        for key in DEFAULTS:
            if key in options:
                merged[key] = bool(options[key])
    return merged


def is_active(options):
    options = normalize(options)
    return options['enabled'] and any(options[key] for key in OPTION_ORDER)


def _shadow(width, height, radius):
    """轻量高斯近似：先画实心圆角矩形，再多次缩小放大做模糊。"""
    shadow = QImage(width, height, QImage.Format_ARGB32_Premultiplied)
    shadow.fill(Qt.transparent)
    painter = QPainter(shadow)
    painter.setRenderHint(QPainter.Antialiasing, True)
    painter.setPen(Qt.NoPen)
    painter.setBrush(QColor(0, 0, 0, SHADOW_ALPHA))
    inset = PADDING // 2
    painter.drawRoundedRect(QRectF(inset, inset, width - inset * 2, height - inset * 2), radius, radius)
    painter.end()
    for factor in (4, 2):
        small = shadow.scaled(max(1, width // factor), max(1, height // factor), Qt.IgnoreAspectRatio,
                              Qt.SmoothTransformation)
        shadow = small.scaled(width, height, Qt.IgnoreAspectRatio, Qt.SmoothTransformation)
    return shadow


def beautify_pixmap(pixmap, options):
    """返回 (美化后的 QPixmap, 四周留白像素)。未启用或没有任何子选项时原样返回，留白为 0。"""
    options = normalize(options)
    if not is_active(options):
        return pixmap, 0
    width, height = pixmap.width(), pixmap.height()
    margin = PADDING if (options['padding'] or options['shadow']) else 0
    radius = RADIUS if options['round'] else 0
    result = QImage(width + margin * 2, height + margin * 2, QImage.Format_ARGB32_Premultiplied)
    result.fill(Qt.transparent)
    painter = QPainter(result)
    painter.setRenderHint(QPainter.Antialiasing, True)
    painter.setRenderHint(QPainter.SmoothPixmapTransform, True)
    if options['shadow']:
        blurred = _shadow(result.width(), result.height(), radius + PADDING // 2 if radius else PADDING // 3)
        painter.drawImage(0, SHADOW_OFFSET, blurred)
    body = QRectF(margin, margin, width, height)
    clip = QPainterPath()
    clip.addRoundedRect(body, radius, radius) if radius else clip.addRect(body)
    painter.save()
    painter.setClipPath(clip)
    source = QPixmap(pixmap)
    source.setDevicePixelRatio(1.0)
    painter.drawPixmap(margin, margin, source)
    painter.restore()
    if options['border']:
        painter.setPen(QPen(BORDER_COLOR, 1))
        painter.setBrush(Qt.NoBrush)
        painter.drawPath(clip)
    painter.end()
    return QPixmap.fromImage(result), margin
