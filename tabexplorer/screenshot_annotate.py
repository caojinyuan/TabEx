"""截图标注：对象模型、绘制、命中检测，以及截图层与贴图共用的编辑逻辑（选中/移动/改色/删除/撤销/重做/橡皮）。"""

import math

from PyQt5.QtCore import QPoint, QPointF, QRectF, Qt, pyqtSignal
from PyQt5.QtGui import (
    QColor, QFont, QFontMetrics, QFontMetricsF, QPainter, QPainterPath, QPainterPathStroker, QPen, QPixmap, QPolygonF,
)
from PyQt5.QtWidgets import QLineEdit

ACCENT = QColor('#2f8cff')
PALETTE = ('#FF3B30', '#FF9500', '#FFCC00', '#34C759', '#0A84FF', '#FFFFFF', '#000000')
WIDTHS = (2, 4, 6)
MOSAIC_BLOCK = 10
BLUR_FACTOR = 8
POLY_STEP = 16
HIT_TOLERANCE = 6
HISTORY_LIMIT = 200
SHAPE_KINDS = ('rect', 'ellipse', 'arrow', 'line')
BRUSH_KINDS = ('pen', 'highlight', 'mosaic', 'blur')
EFFECT_KINDS = ('mosaic', 'blur')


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

    def clone(self):
        other = _Item(self.kind, self.color, self.width, self.p1)
        other.p2 = QPointF(self.p2)
        other.points = [QPointF(point) for point in self.points]
        other.text = self.text
        other.number = self.number
        return other

    def translate(self, dx, dy):
        self.p1 = QPointF(self.p1.x() + dx, self.p1.y() + dy)
        self.p2 = QPointF(self.p2.x() + dx, self.p2.y() + dy)
        self.points = [QPointF(point.x() + dx, point.y() + dy) for point in self.points]

    def assign_geometry(self, other):
        self.p1, self.p2 = QPointF(other.p1), QPointF(other.p2)
        self.points = [QPointF(point) for point in other.points]


def _rect_between(a, b):
    """两点之间的矩形，宽高等于坐标差（QRect(QPoint, QPoint) 会多算 1 像素）。"""
    from PyQt5.QtCore import QRect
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


def _stroked(path, width):
    stroker = QPainterPathStroker()
    stroker.setWidth(width)
    stroker.setCapStyle(Qt.RoundCap)
    stroker.setJoinStyle(Qt.RoundJoin)
    return stroker.createStroke(path)


def _visual_width(item):
    if item.kind in EFFECT_KINDS:
        return item.width * 5 + 6
    if item.kind == 'highlight':
        return item.width * 3 + 8
    return item.width


def _text_rect(item):
    metrics = QFontMetricsF(_text_font(item.width))
    return QRectF(item.p1.x(), item.p1.y(), max(8.0, metrics.horizontalAdvance(item.text)), metrics.height())


def _number_radius(item):
    return 9 + item.width * 2


def item_shape(item, tolerance=HIT_TOLERANCE):
    """条目可被点中的区域（描边类按线宽加容差展开）。"""
    kind = item.kind
    path = QPainterPath()
    if kind in ('rect', 'ellipse'):
        rect = QRectF(item.p1, item.p2).normalized()
        path.addRect(rect) if kind == 'rect' else path.addEllipse(rect)
        return _stroked(path, max(item.width, tolerance * 2))
    if kind in ('line', 'arrow'):
        return _stroked(_polyline([item.p1, item.p2]), max(item.width, tolerance * 2))
    if kind in ('polyarrow',) + BRUSH_KINDS:
        return _stroked(_polyline(item.points), max(_visual_width(item), tolerance * 2))
    if kind == 'text':
        path.addRect(_text_rect(item).adjusted(-tolerance, -tolerance, tolerance, tolerance))
    elif kind == 'number':
        radius = _number_radius(item) + tolerance
        path.addEllipse(item.p1, radius, radius)
    return path


def item_bounds(item):
    return item_shape(item, 0).boundingRect()


def hit_item(item, pos, tolerance=HIT_TOLERANCE):
    return item_shape(item, tolerance).contains(QPointF(pos))


def _paint_arrow_points(painter, points, color, width):
    if len(points) < 2:
        return
    tip = points[-1]
    previous = next((point for point in reversed(points[:-1])
                     if math.hypot(tip.x() - point.x(), tip.y() - point.y()) >= 1), None)
    if previous is None:
        return
    dx, dy = tip.x() - previous.x(), tip.y() - previous.y()
    length = math.hypot(dx, dy)
    ux, uy = dx / length, dy / length
    head = min(max(length, 8.0), max(12.0, width * 4.5))
    half = head * 0.45
    base = QPointF(tip.x() - ux * head, tip.y() - uy * head)
    painter.setPen(QPen(color, width, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
    painter.setBrush(Qt.NoBrush)
    painter.drawPath(_polyline(list(points[:-1]) + [base]))
    painter.setBrush(color)
    painter.drawPolygon(QPolygonF([tip, QPointF(base.x() - uy * half, base.y() + ux * half),
                                   QPointF(base.x() + uy * half, base.y() - ux * half)]))


def _paint_arrow(painter, item):
    _paint_arrow_points(painter, [item.p1, item.p2], item.color, item.width)


def _paint_item(painter, item, effects):
    """painter 使用叠加层逻辑坐标；最终输出时由调用方设置平移/缩放。effects 为 {'mosaic'|'blur': QPixmap}。"""
    painter.save()
    painter.setRenderHint(QPainter.Antialiasing, True)
    kind = item.kind
    if kind in ('rect', 'ellipse'):
        painter.setPen(QPen(item.color, item.width, Qt.SolidLine, Qt.SquareCap, Qt.MiterJoin))
        painter.setBrush(Qt.NoBrush)
        rect = QRectF(item.p1, item.p2).normalized()
        painter.drawRect(rect) if kind == 'rect' else painter.drawEllipse(rect)
    elif kind == 'line':
        painter.setPen(QPen(item.color, item.width, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
        painter.drawLine(item.p1, item.p2)
    elif kind == 'arrow':
        _paint_arrow(painter, item)
    elif kind == 'polyarrow':
        _paint_arrow_points(painter, item.points, item.color, item.width)
    elif kind == 'pen':
        painter.setPen(QPen(item.color, item.width, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
        painter.setBrush(Qt.NoBrush)
        painter.drawPath(_polyline(item.points))
    elif kind == 'highlight':
        color = QColor(item.color)
        color.setAlpha(110)
        painter.setPen(QPen(color, _visual_width(item), Qt.SolidLine, Qt.FlatCap, Qt.RoundJoin))
        painter.setBrush(Qt.NoBrush)
        painter.drawPath(_polyline(item.points))
    elif kind in EFFECT_KINDS:
        pixmap = (effects or {}).get(kind)
        if pixmap is not None:
            painter.setClipPath(_stroked(_polyline(item.points), _visual_width(item)), Qt.IntersectClip)
            painter.drawPixmap(0, 0, pixmap)
    elif kind == 'text':
        font = _text_font(item.width)
        painter.setFont(font)
        painter.setPen(item.color)
        painter.drawText(QPointF(item.p1.x(), item.p1.y() + QFontMetricsF(font).ascent()), item.text)
    elif kind == 'number':
        radius = _number_radius(item)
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


def build_effects(image, dpr, kinds):
    """基于物理像素图生成马赛克/模糊底图（逻辑坐标绘制，因此设置设备像素比）。"""
    width, height = image.width(), image.height()
    result = {}
    if 'mosaic' in kinds:
        small = image.scaled(max(1, width // MOSAIC_BLOCK), max(1, height // MOSAIC_BLOCK),
                             Qt.IgnoreAspectRatio, Qt.SmoothTransformation)
        pixmap = QPixmap.fromImage(small.scaled(width, height, Qt.IgnoreAspectRatio, Qt.FastTransformation))
        pixmap.setDevicePixelRatio(dpr)
        result['mosaic'] = pixmap
    if 'blur' in kinds:
        small = image.scaled(max(1, width // BLUR_FACTOR), max(1, height // BLUR_FACTOR),
                             Qt.IgnoreAspectRatio, Qt.SmoothTransformation)
        mid = small.scaled(max(1, width // 3), max(1, height // 3), Qt.IgnoreAspectRatio, Qt.SmoothTransformation)
        pixmap = QPixmap.fromImage(mid.scaled(width, height, Qt.IgnoreAspectRatio, Qt.SmoothTransformation))
        pixmap.setDevicePixelRatio(dpr)
        result['blur'] = pixmap
    return result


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


class AnnotationMixin:
    """画布无关的标注编辑逻辑。宿主需继承 QWidget，并提供：
    _effect_source() -> (QImage 物理像素, dpr)；_on_history_changed()；_on_item_selected(item|None)。
    宿主使用 self._mode 区分交互状态；本混入使用 'draw'、'item-move'、'erase'。"""

    def _init_annotations(self):
        self._items = []
        self._draft = None
        self._selected = None
        self._tool = ''
        self._color = QColor(PALETTE[0])
        self._width = WIDTHS[1]
        self._text_edit = None
        self._editing_text = None
        self._history = [[]]
        self._hist_pos = 0
        self._effects = {}
        self._item_press = None
        self._item_origin = None
        self._item_moved = False
        self._erased = False

    # -- 特效底图
    def _invalidate_effects(self):
        self._effects = {}

    def _effect_pixmaps(self):
        needed = {item.kind for item in self._items + ([self._draft] if self._draft else [])
                  if item.kind in EFFECT_KINDS}
        missing = needed - set(self._effects)
        if missing:
            image, dpr = self._effect_source()
            self._effects.update(build_effects(image, dpr, missing))
        return {kind: pixmap for kind, pixmap in self._effects.items() if kind in needed} or None

    def _paint_items(self, painter):
        effects = self._effect_pixmaps()
        for item in self._items:
            _paint_item(painter, item, effects)
        if self._draft is not None:
            _paint_item(painter, self._draft, effects)
        selected = self._selected
        if selected is not None and selected in self._items:
            painter.save()
            painter.setBrush(Qt.NoBrush)
            painter.setPen(QPen(ACCENT, 1, Qt.DashLine))
            painter.drawRect(item_bounds(selected).adjusted(-4, -4, 4, 4))
            painter.restore()

    def _paint_items_for_output(self, painter):
        effects = self._effect_pixmaps()
        for item in self._items:
            _paint_item(painter, item, effects)

    # -- 历史
    def _snapshot(self):
        return [item.clone() for item in self._items]

    def _push_history(self):
        del self._history[self._hist_pos + 1:]
        self._history.append(self._snapshot())
        if len(self._history) > HISTORY_LIMIT:
            del self._history[0]
        self._hist_pos = len(self._history) - 1
        self._on_history_changed()

    def _reset_history(self):
        self._history, self._hist_pos = [[]], 0
        self._on_history_changed()

    def can_undo(self):
        return self._hist_pos > 0

    def can_redo(self):
        return self._hist_pos < len(self._history) - 1

    def _restore(self):
        self._items = [item.clone() for item in self._history[self._hist_pos]]
        self._selected = None
        self._on_item_selected(None)
        self._on_history_changed()
        self.update()

    def _undo(self):
        if self._text_edit is not None:
            return
        if self._hist_pos > 0:
            self._hist_pos -= 1
            self._restore()

    def _redo(self):
        if self._text_edit is not None:
            return
        if self._hist_pos < len(self._history) - 1:
            self._hist_pos += 1
            self._restore()

    # -- 命中与选中
    def _item_at(self, pos, tolerance=HIT_TOLERANCE):
        for item in reversed(self._items):
            if hit_item(item, pos, tolerance):
                return item
        return None

    def _select_item(self, item):
        self._selected = item
        self._on_item_selected(item)
        self.update()

    def _delete_selected(self):
        item = self._selected
        if item is None or item not in self._items:
            return False
        self._items.remove(item)
        self._selected = None
        self._push_history()
        self._on_item_selected(None)
        self.update()
        return True

    def _nudge_selected(self, dx, dy):
        item = self._selected
        if item is None or item not in self._items:
            return False
        item.translate(dx, dy)
        self._push_history()
        self.update()
        return True

    def _recolor_selected(self, color):
        item = self._selected
        if item is None or item not in self._items or item.kind in EFFECT_KINDS or item.color == color:
            return
        item.color = QColor(color)
        self._push_history()
        self.update()

    def _rewidth_selected(self, width):
        item = self._selected
        if item is None or item not in self._items or item.width == width:
            return
        item.width = width
        self._push_history()
        self.update()

    # -- 鼠标交互
    def _ann_press(self, pos):
        """返回 True 表示标注层已处理该次按下。"""
        if self._tool:
            self._selected = None
            self._on_item_selected(None)
            self._start_draw(pos)
            return True
        item = self._item_at(pos)
        if item is None:
            if self._selected is not None:
                self._select_item(None)
            return False
        self._select_item(item)
        self._mode = 'item-move'
        self._item_press = QPointF(pos)
        self._item_origin = item.clone()
        self._item_moved = False
        return True

    def _ann_move(self, pos):
        mode = self._mode
        if mode == 'draw':
            self._extend_draft(pos)
        elif mode == 'item-move' and self._selected is not None:
            dx, dy = pos.x() - self._item_press.x(), pos.y() - self._item_press.y()
            if dx or dy:
                self._item_moved = True
            moved = self._item_origin.clone()
            moved.translate(dx, dy)
            self._selected.assign_geometry(moved)
        elif mode == 'erase':
            self._erase_at(pos)

    def _ann_release(self, mode):
        if mode == 'draw':
            self._commit_draft()
        elif mode == 'item-move':
            if self._item_moved:
                self._push_history()
            self._item_press = self._item_origin = None
        elif mode == 'erase':
            if self._erased:
                self._erased = False
                self._push_history()

    def _erase_at(self, pos):
        for item in reversed(list(self._items)):
            if hit_item(item, pos, HIT_TOLERANCE + 3):
                self._items.remove(item)
                self._erased = True
                if item is self._selected:
                    self._selected = None
                    self._on_item_selected(None)
        self.update()

    def _start_draw(self, pos):
        if self._tool == 'text':
            self._begin_text(pos)
            return
        if self._tool == 'eraser':
            self._mode, self._erased = 'erase', False
            self._erase_at(pos)
            return
        item = _Item(self._tool, self._color, self._width, pos)
        if self._tool == 'number':
            item.number = 1 + max((other.number for other in self._items if other.kind == 'number'), default=0)
            self._items.append(item)
            self._push_history()
            self.update()
            return
        self._draft, self._mode = item, 'draw'

    def _extend_draft(self, pos):
        draft = self._draft
        if draft is None:
            return
        draft.p2 = QPointF(pos)
        if draft.kind in BRUSH_KINDS:
            draft.points.append(QPointF(pos))
        elif draft.kind == 'polyarrow':
            if len(draft.points) < 2:
                draft.points.append(QPointF(pos))
            else:
                draft.points[-1] = QPointF(pos)
                last, anchor = draft.points[-1], draft.points[-2]
                if math.hypot(last.x() - anchor.x(), last.y() - anchor.y()) > POLY_STEP:
                    draft.points.append(QPointF(pos))

    def _commit_draft(self):
        draft, self._draft = self._draft, None
        if draft is None:
            return
        if draft.kind in SHAPE_KINDS and math.hypot(draft.p2.x() - draft.p1.x(), draft.p2.y() - draft.p1.y()) < 3:
            return
        if draft.kind == 'polyarrow':
            if len(draft.points) < 2 or math.hypot(draft.p2.x() - draft.p1.x(), draft.p2.y() - draft.p1.y()) < 6:
                return
            draft.points[-1] = QPointF(draft.p2)
        self._items.append(draft)
        self._push_history()

    # -- 文字
    def _begin_text(self, pos, text='', color=None, width=None):
        if self._text_edit is not None:
            self._finish_text(True)
        color = QColor(color) if color is not None else QColor(self._color)
        width = width if width is not None else self._width
        font = _text_font(width)
        edit = _TextInput(self)
        edit.setFont(font)
        edit.setText(text)
        edit.setFixedHeight(QFontMetrics(font).height() + 2)
        edit.setStyleSheet(f"QLineEdit {{ background: rgba(255,255,255,70); color: {color.name()}; "
                           f"border: 1px dashed {color.name()}; padding: 0px; margin: 0px; }}")
        edit.setFixedWidth(max(80, QFontMetrics(font).horizontalAdvance(text) + 14))
        edit.move(QPoint(round(pos.x()), round(pos.y())))
        edit.textChanged.connect(lambda value, e=edit: e.setFixedWidth(
            min(max(80, QFontMetrics(e.font()).horizontalAdvance(value) + 14), max(80, self.width() - e.x()))))
        edit.committed.connect(lambda: self._finish_text(True))
        edit.cancelled.connect(lambda: self._finish_text(False))
        edit._annotation_color, edit._annotation_width = color, width
        self._text_edit = edit
        edit.show()
        edit.setFocus()
        edit.selectAll() if text else None

    def _edit_text_item(self, item):
        if item not in self._items:
            return
        self._finish_text(True)
        index = self._items.index(item)
        self._items.remove(item)
        self._editing_text = (item, index)
        self._selected = None
        self._on_item_selected(None)
        self._begin_text(QPoint(round(item.p1.x()) - 2, round(item.p1.y()) - 1), item.text, item.color, item.width)
        self.update()

    def _finish_text(self, commit):
        edit, self._text_edit = self._text_edit, None
        editing, self._editing_text = self._editing_text, None
        if edit is None:
            if editing is not None:
                self._items.insert(editing[1], editing[0])
            return
        text = edit.text().strip()
        changed = False
        if commit and text:
            if editing is not None:
                item, index = editing
                changed = text != item.text
                item.text = text
                self._items.insert(index, item)
            else:
                item = _Item('text', edit._annotation_color, edit._annotation_width, edit.pos() + QPoint(2, 1))
                item.text = text
                item.color = QColor(edit._annotation_color)
                self._items.append(item)
                changed = True
        elif editing is not None:
            if commit:
                changed = True
            else:
                self._items.insert(editing[1], editing[0])
        edit.hide()
        edit.deleteLater()
        if changed:
            self._push_history()
        self.setFocus()
        self.update()

    # -- 键盘
    def _ann_key(self, event):
        key, mods = event.key(), event.modifiers()
        ctrl = bool(mods & Qt.ControlModifier)
        if ctrl and key == Qt.Key_Z and not mods & Qt.ShiftModifier:
            self._undo()
        elif ctrl and (key == Qt.Key_Y or (key == Qt.Key_Z and mods & Qt.ShiftModifier)):
            self._redo()
        elif key in (Qt.Key_Delete, Qt.Key_Backspace) and self._selected is not None:
            self._delete_selected()
        elif self._selected is not None and not ctrl and key in (Qt.Key_Left, Qt.Key_Right, Qt.Key_Up, Qt.Key_Down):
            step = 10 if mods & Qt.ShiftModifier else 1
            self._nudge_selected({Qt.Key_Left: -step, Qt.Key_Right: step}.get(key, 0),
                                 {Qt.Key_Up: -step, Qt.Key_Down: step}.get(key, 0))
        else:
            return False
        return True
