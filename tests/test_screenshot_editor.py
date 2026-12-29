"""Screenshot editing: vector icons, editable annotations, snapping, ratio lock, exact geometry, beautify, pin editing."""

import unittest
from unittest.mock import Mock, patch

from PyQt5.QtCore import QEvent, QPoint, QPointF, QRect, Qt
from PyQt5.QtGui import QColor, QImage, QMouseEvent, QPixmap
from PyQt5.QtTest import QTest
from PyQt5.QtWidgets import QApplication

from tabexplorer import screenshot, screenshot_annotate as annotate, screenshot_beautify as beautify
from tabexplorer import screenshot_icons as icons
from tabexplorer.screenshot_toolbar import ACTIONS, PIN_ACTIONS, TOOLS


class _FakeScreen:
    def __init__(self, geometry, dpr):
        self._geometry, self._dpr = geometry, dpr

    def geometry(self):
        return self._geometry

    def availableGeometry(self):
        return self._geometry

    def devicePixelRatio(self):
        return self._dpr


def _send(widget, kind, pos, button=Qt.LeftButton, buttons=Qt.LeftButton, mods=Qt.NoModifier):
    event = QMouseEvent(kind, QPointF(pos), QPointF(widget.mapToGlobal(pos)), button, buttons, mods)
    QApplication.sendEvent(widget, event)


def _drag(widget, start, end, mods=Qt.NoModifier):
    _send(widget, QEvent.MouseButtonPress, start, mods=mods)
    _send(widget, QEvent.MouseMove, QPoint((start.x() + end.x()) // 2, (start.y() + end.y()) // 2), Qt.NoButton,
          mods=mods)
    _send(widget, QEvent.MouseMove, end, Qt.NoButton, mods=mods)
    _send(widget, QEvent.MouseButtonRelease, end, Qt.LeftButton, Qt.NoButton, mods=mods)


def _click(widget, pos):
    _send(widget, QEvent.MouseButtonPress, pos)
    _send(widget, QEvent.MouseButtonRelease, pos, Qt.LeftButton, Qt.NoButton)


class EditorTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def make_overlay(self, dpr=1.0, windows=(), controller=None):
        geometry = QRect(100, 50, 400, 300)
        physical = QPixmap(round(400 * dpr), round(300 * dpr))
        physical.fill(QColor('#ffffff'))
        physical.setDevicePixelRatio(dpr)
        overlay = screenshot.ScreenshotOverlay(controller or Mock(beautify_options=Mock(return_value={})),
                                               _FakeScreen(geometry, dpr), physical, list(windows))
        self.addCleanup(overlay.deleteLater)
        return overlay

    def selected_overlay(self, **kwargs):
        overlay = self.make_overlay(**kwargs)
        overlay.show()
        _drag(overlay, QPoint(10, 10), QPoint(310, 250))
        return overlay

    def draw(self, overlay, tool, start, end):
        overlay._tool = tool
        _drag(overlay, start, end)
        overlay._tool = ''

    # ---------------------------------------------------------------- icons
    def test_every_toolbar_button_has_a_vector_icon_and_no_glyph_text(self):
        for name in {icon for _n, icon, _l in TOOLS + ACTIONS + PIN_ACTIONS}:
            with self.subTest(icon=name):
                icon = icons.make_icon(name)
                pixmap = icon.pixmap(20, 20)
                self.assertFalse(pixmap.isNull())
                image = pixmap.toImage()
                opaque = sum(1 for y in range(image.height()) for x in range(image.width())
                             if image.pixelColor(x, y).alpha() > 40)
                self.assertGreater(opaque, 8, name)
                self.assertFalse(icon.pixmap(20, 20, screenshot.QIcon.Disabled).isNull())
        overlay = self.selected_overlay()
        for button in list(overlay._toolbar._tool_buttons.values()) + list(overlay._toolbar._action_buttons.values()):
            self.assertEqual(button.text(), '')
            self.assertFalse(button.icon().isNull())
            self.assertTrue(button.accessibleName())
            self.assertFalse(button.isHidden())

    def test_icons_are_cached_and_unknown_names_are_rejected(self):
        self.assertIs(icons.make_icon('rect'), icons.make_icon('rect'))
        with self.assertRaises(KeyError):
            icons.make_icon('nope')

    # ---------------------------------------------------------------- annotations
    def test_new_tools_draw_commit_and_render(self):
        overlay = self.selected_overlay()
        overlay._color, overlay._width = QColor('#FF0000'), 4
        for tool in ('line', 'highlight', 'blur', 'polyarrow'):
            before = len(overlay._items)
            self.draw(overlay, tool, QPoint(40, 60 + before * 20), QPoint(180, 80 + before * 20))
            self.assertEqual(len(overlay._items), before + 1, tool)
            self.assertEqual(overlay._items[-1].kind, tool)
        image = overlay.render_result().toImage()
        self.assertEqual(image.width(), 300)
        self.assertTrue(overlay.can_undo())
        self.assertFalse(overlay.can_redo())

    def test_tiny_shapes_are_not_committed(self):
        overlay = self.selected_overlay()
        for tool in ('rect', 'line', 'arrow', 'polyarrow'):
            self.draw(overlay, tool, QPoint(60, 60), QPoint(61, 60))
        self.assertEqual(overlay._items, [])

    def test_redo_restores_what_undo_removed_and_a_new_edit_clears_redo(self):
        overlay = self.selected_overlay()
        self.draw(overlay, 'rect', QPoint(30, 30), QPoint(90, 80))
        self.draw(overlay, 'line', QPoint(30, 100), QPoint(120, 130))
        self.assertEqual(len(overlay._items), 2)
        QTest.keyClick(overlay, Qt.Key_Z, Qt.ControlModifier)
        self.assertEqual(len(overlay._items), 1)
        self.assertTrue(overlay.can_redo())
        self.assertTrue(overlay._toolbar._action_buttons['redo'].isEnabled())
        QTest.keyClick(overlay, Qt.Key_Y, Qt.ControlModifier)
        self.assertEqual([item.kind for item in overlay._items], ['rect', 'line'])
        QTest.keyClick(overlay, Qt.Key_Z, Qt.ControlModifier)
        QTest.keyClick(overlay, Qt.Key_Z, Qt.ControlModifier | Qt.ShiftModifier)
        self.assertEqual(len(overlay._items), 2)
        overlay._undo()
        overlay._toolbar._action_buttons['redo'].click()
        self.assertEqual(len(overlay._items), 2)
        overlay._undo()
        self.draw(overlay, 'ellipse', QPoint(150, 150), QPoint(200, 200))
        self.assertFalse(overlay.can_redo())

    def test_clicking_an_annotation_selects_and_dragging_moves_it(self):
        overlay = self.selected_overlay()
        self.draw(overlay, 'rect', QPoint(50, 50), QPoint(150, 120))
        item = overlay._items[0]
        sel_before = QRect(overlay._sel)
        _click(overlay, QPoint(50, 85))
        self.assertIs(overlay._selected, item)
        _drag(overlay, QPoint(50, 85), QPoint(80, 105))
        self.assertEqual(overlay._sel, sel_before)
        self.assertEqual((item.p1.x(), item.p1.y(), item.p2.x(), item.p2.y()), (80, 70, 180, 140))
        overlay._undo()
        self.assertEqual((overlay._items[0].p1.x(), overlay._items[0].p1.y()), (50, 50))
        overlay._redo()
        self.assertEqual((overlay._items[0].p1.x(), overlay._items[0].p1.y()), (80, 70))

    def test_clicking_empty_area_deselects_and_still_moves_the_selection(self):
        overlay = self.selected_overlay()
        self.draw(overlay, 'rect', QPoint(50, 50), QPoint(90, 90))
        _click(overlay, QPoint(50, 70))
        self.assertIsNotNone(overlay._selected)
        before = QRect(overlay._sel)
        _drag(overlay, QPoint(200, 200), QPoint(215, 210))
        self.assertIsNone(overlay._selected)
        self.assertEqual(overlay._sel, before.translated(15, 10))

    def test_selected_annotation_can_be_recolored_deleted_and_nudged(self):
        overlay = self.selected_overlay()
        self.draw(overlay, 'rect', QPoint(50, 50), QPoint(150, 120))
        _click(overlay, QPoint(50, 85))
        overlay._toolbar._pick_color('#34C759')
        self.assertEqual(overlay._items[0].color, QColor('#34C759'))
        self.assertEqual(overlay._color, QColor('#34C759'))
        QTest.keyClick(overlay, Qt.Key_Right, Qt.ShiftModifier)
        self.assertEqual(overlay._items[0].p1.x(), 60)
        overlay._toolbar._pick_width(6)
        self.assertEqual(overlay._items[0].width, 6)
        QTest.keyClick(overlay, Qt.Key_Delete)
        self.assertEqual(overlay._items, [])
        self.assertIsNone(overlay._selected)
        overlay._undo()
        self.assertEqual(len(overlay._items), 1)

    def test_selecting_an_annotation_shows_its_options_in_the_toolbar(self):
        overlay = self.selected_overlay()
        self.draw(overlay, 'rect', QPoint(50, 50), QPoint(150, 120))
        overlay._toolbar.clear_tool()
        self.assertFalse(overlay._toolbar._options.isVisibleTo(overlay._toolbar))
        _click(overlay, QPoint(50, 85))
        self.assertTrue(overlay._toolbar._options.isVisibleTo(overlay._toolbar))

    def test_eraser_removes_touched_annotations_in_one_undo_step(self):
        overlay = self.selected_overlay()
        self.draw(overlay, 'rect', QPoint(30, 30), QPoint(80, 80))
        self.draw(overlay, 'rect', QPoint(120, 30), QPoint(170, 80))
        self.draw(overlay, 'rect', QPoint(30, 150), QPoint(80, 200))
        overlay._tool = 'eraser'
        _drag(overlay, QPoint(30, 50), QPoint(170, 50))
        overlay._tool = ''
        self.assertEqual(len(overlay._items), 1)
        overlay._undo()
        self.assertEqual(len(overlay._items), 3)

    def test_text_annotation_can_be_edited_by_double_click(self):
        overlay = self.selected_overlay()
        overlay._tool = 'text'
        _click(overlay, QPoint(60, 60))
        overlay._text_edit.setText('hello')
        overlay._finish_text(True)
        overlay._tool = ''
        self.assertEqual([item.text for item in overlay._items], ['hello'])
        item = overlay._items[0]
        self.assertTrue(annotate.hit_item(item, QPointF(item.p1.x() + 4, item.p1.y() + 4)))
        _send(overlay, QEvent.MouseButtonDblClick, QPoint(int(item.p1.x()) + 4, int(item.p1.y()) + 4))
        self.assertIsNotNone(overlay._text_edit)
        self.assertEqual(overlay._text_edit.text(), 'hello')
        overlay._text_edit.setText('world')
        overlay._finish_text(True)
        self.assertEqual([i.text for i in overlay._items], ['world'])
        overlay._undo()
        self.assertEqual([i.text for i in overlay._items], ['hello'])
        overlay._items[0]
        overlay._tool = 'text'
        _click(overlay, QPoint(150, 150))
        overlay._text_edit.setText('x')
        overlay._finish_text(False)
        self.assertEqual(len(overlay._items), 1)

    def test_blur_changes_pixels_and_does_not_leak_outside_the_stroke(self):
        overlay = self.make_overlay()
        pixmap = overlay._shot
        from PyQt5.QtGui import QPainter
        painter = QPainter(pixmap)
        for x in range(0, 400, 4):
            painter.fillRect(x, 0, 2, 300, QColor('#000000'))
        painter.end()
        overlay._image = pixmap.toImage()
        overlay.show()
        _drag(overlay, QPoint(0, 0), QPoint(400, 300))
        overlay._width = 2
        self.draw(overlay, 'blur', QPoint(100, 150), QPoint(200, 150))
        image = overlay.render_result().toImage()
        inside = image.pixelColor(150, 150)
        self.assertTrue(0 < inside.red() < 255, inside.name())
        self.assertEqual(image.pixelColor(300, 20), overlay._image.pixelColor(300, 20))

    def test_numbers_never_repeat_after_a_deletion_in_the_middle(self):
        overlay = self.selected_overlay()
        overlay._tool = 'number'
        for x in (30, 80, 130):
            _click(overlay, QPoint(x, 100))
        overlay._tool = ''
        _click(overlay, QPoint(80, 100))
        QTest.keyClick(overlay, Qt.Key_Delete)
        overlay._tool = 'number'
        _click(overlay, QPoint(200, 100))
        self.assertEqual(sorted(item.number for item in overlay._items), [1, 3, 4])

    # ---------------------------------------------------------------- snapping
    def test_dragging_a_selection_snaps_to_window_edges_and_alt_disables_it(self):
        windows = [(1, QRect(100 + 100, 50 + 80, 200, 150))]
        overlay = self.make_overlay(windows=windows)
        overlay.show()
        _drag(overlay, QPoint(96, 76), QPoint(250, 200))
        self.assertEqual((overlay._sel.left(), overlay._sel.top()), (100, 80))
        overlay._reset_or_close()
        _drag(overlay, QPoint(96, 76), QPoint(250, 200), mods=Qt.AltModifier)
        self.assertEqual((overlay._sel.left(), overlay._sel.top()), (96, 76))

    def test_snap_points_prefer_the_nearest_line_within_range_only(self):
        overlay = self.make_overlay(windows=[(1, QRect(100 + 100, 50 + 100, 100, 100))])
        self.assertEqual(overlay._snap_point(QPoint(103, 97)), QPoint(100, 100))
        self.assertEqual(overlay._snap_point(QPoint(120, 130)), QPoint(120, 130))
        self.assertEqual(overlay._snap_guides, [])

    # ---------------------------------------------------------------- ratio / geometry
    def test_shift_drag_creates_a_square_and_a_ratio_is_respected(self):
        overlay = self.make_overlay()
        overlay.show()
        _drag(overlay, QPoint(20, 20), QPoint(220, 120), mods=Qt.ShiftModifier)
        self.assertEqual((overlay._sel.width(), overlay._sel.height()), (200, 200))
        overlay._reset_or_close()
        overlay._ratio = 16 / 9
        _drag(overlay, QPoint(20, 20), QPoint(180, 200))
        self.assertGreaterEqual(overlay._sel.width(), 160)
        self.assertGreaterEqual(overlay._sel.height(), 180)
        self.assertAlmostEqual(overlay._sel.height() / overlay._sel.width(), 9 / 16, delta=0.01)
        self.assertTrue(overlay.rect().contains(overlay._sel))

    def test_square_drag_stays_inside_the_screen(self):
        overlay = self.make_overlay()
        _drag(overlay, QPoint(300, 200), QPoint(399, 20), mods=Qt.ShiftModifier)
        self.assertTrue(overlay.rect().contains(overlay._sel))
        self.assertEqual(overlay._sel.width(), overlay._sel.height())

    def test_choosing_a_ratio_adjusts_the_existing_selection(self):
        overlay = self.selected_overlay()
        overlay._on_ratio(1.0)
        self.assertEqual(overlay._sel.width(), overlay._sel.height())
        overlay._on_ratio(16 / 9)
        self.assertAlmostEqual(overlay._sel.width() / overlay._sel.height(), 16 / 9, delta=0.05)
        self.assertTrue(overlay.rect().contains(overlay._sel))
        overlay._on_ratio(0)
        self.assertEqual(overlay._ratio, 0.0)

    def test_resizing_with_a_ratio_locked_keeps_the_ratio(self):
        overlay = self.selected_overlay()
        overlay._on_ratio(1.0)
        self.assertTrue(overlay._sel.width() == overlay._sel.height())
        handle = overlay._handle_points()['br']
        _drag(overlay, QPoint(int(handle.x()), int(handle.y())), QPoint(int(handle.x()) - 40, int(handle.y()) - 10))
        self.assertEqual(overlay._sel.width(), overlay._sel.height())
        side = overlay._handle_points()['r']
        before = overlay._sel.width()
        _drag(overlay, QPoint(int(side.x()), int(side.y())), QPoint(int(side.x()) - 20, int(side.y())))
        self.assertEqual(overlay._sel.width(), overlay._sel.height())
        self.assertLess(overlay._sel.width(), before)

    def test_geometry_panel_shows_physical_values_and_edits_move_the_selection(self):
        overlay = self.selected_overlay(dpr=1.25)
        toolbar = overlay._toolbar
        source = overlay._source_rect()
        spins = toolbar._geometry_spins
        self.assertEqual((spins['x'].value(), spins['y'].value(), spins['w'].value(), spins['h'].value()),
                         (source.x(), source.y(), source.width(), source.height()))
        spins['w'].setValue(250)
        self.assertEqual(overlay._source_rect().width(), 250)
        spins['x'].setValue(125)
        self.assertEqual(overlay._sel.left(), 100)
        spins['y'].setValue(10 ** 5 - 1)
        self.assertTrue(overlay.rect().contains(overlay._sel))
        _drag(overlay, QPoint(150, 120), QPoint(160, 125))
        self.assertEqual(spins['x'].value(), overlay._source_rect().x())

    def test_geometry_width_edit_respects_a_locked_ratio(self):
        overlay = self.selected_overlay()
        overlay._ratio = 2.0
        overlay._on_geometry_edited(overlay._source_rect().x(), overlay._source_rect().y(), 200,
                                    overlay._source_rect().height())
        self.assertEqual(overlay._source_rect().height(), 100)

    # ---------------------------------------------------------------- beautify
    def test_beautify_adds_padding_rounds_corners_and_shadow(self):
        source = QPixmap(100, 60)
        source.fill(QColor('#ff0000'))
        same, margin = beautify.beautify_pixmap(source, {})
        self.assertIs(same, source)
        self.assertEqual(margin, 0)
        result, margin = beautify.beautify_pixmap(source, {'enabled': True, 'padding': True, 'round': True,
                                                           'shadow': True, 'border': True})
        self.assertEqual(margin, beautify.PADDING)
        self.assertEqual((result.width(), result.height()), (100 + margin * 2, 60 + margin * 2))
        image = result.toImage()
        self.assertEqual(image.pixelColor(margin + 50, margin + 30).red(), 255)
        corner = image.pixelColor(margin + 1, margin + 1)
        self.assertLess(corner.alpha(), 255 if corner.red() == 255 else 256)
        self.assertNotEqual(image.pixelColor(margin + 1, margin + 1), QColor('#ff0000'))
        below = image.pixelColor(margin + 50, margin + 60 + 8)
        self.assertGreater(below.alpha(), 0)
        self.assertEqual(image.pixelColor(2, 2).alpha() < 40, True)

    def test_beautify_options_are_normalised_and_enabled_only_when_something_is_on(self):
        self.assertFalse(beautify.is_active({'enabled': True, 'padding': False, 'round': False, 'shadow': False,
                                             'border': False}))
        self.assertFalse(beautify.is_active({'padding': True}))
        self.assertTrue(beautify.is_active({'enabled': True, 'round': True}))
        self.assertEqual(beautify.normalize('garbage'), beautify.DEFAULTS)
        self.assertEqual(beautify.normalize({'shadow': 0, 'junk': 1})['shadow'], False)

    def test_copy_applies_beautify_and_pin_keeps_the_image_in_place(self):
        controller = Mock(beautify_options=Mock(return_value={'enabled': True, 'padding': True, 'round': False,
                                                              'shadow': False, 'border': False}))
        overlay = self.make_overlay(controller=controller)
        overlay.show()
        _drag(overlay, QPoint(20, 20), QPoint(120, 90))
        with patch.object(screenshot.QApplication, 'clipboard') as clipboard:
            overlay._perform('copy')
        pixmap = clipboard.return_value.setPixmap.call_args.args[0]
        self.assertEqual((pixmap.width(), pixmap.height()), (100 + 72, 70 + 72))
        overlay = self.make_overlay(controller=controller)
        overlay.show()
        _drag(overlay, QPoint(20, 20), QPoint(120, 90))
        overlay._perform('pin')
        position = controller.pin.call_args.args[1]
        self.assertEqual(position, QPoint(100 + 20 - 36, 50 + 20 - 36))

    def test_beautify_toggle_is_saved_through_the_controller(self):
        controller = Mock(beautify_options=Mock(return_value={}))
        overlay = self.make_overlay(controller=controller)
        overlay.show()
        _drag(overlay, QPoint(20, 20), QPoint(150, 120))
        overlay._toolbar._action_buttons['beautify'].click()
        controller.set_beautify_options.assert_called()
        saved = controller.set_beautify_options.call_args.args[0]
        self.assertTrue(saved['enabled'])
        overlay._toolbar._beautify_boxes['shadow'].click()
        self.assertFalse(controller.set_beautify_options.call_args.args[0]['shadow'])

    def test_controller_persists_beautify_options_in_config(self):
        owner = Mock()
        owner.config = {}
        controller = screenshot.ScreenshotController.__new__(screenshot.ScreenshotController)
        controller.parent = lambda: owner
        self.assertEqual(controller.beautify_options(), beautify.DEFAULTS)
        controller.set_beautify_options({'enabled': True, 'shadow': False})
        self.assertTrue(owner.config['screenshot_beautify']['enabled'])
        self.assertFalse(owner.config['screenshot_beautify']['shadow'])
        owner.save_config.assert_called_once()
        controller.set_beautify_options({'enabled': True, 'shadow': False})
        owner.save_config.assert_called_once()

    # ---------------------------------------------------------------- pin editing
    def make_pin(self):
        pixmap = QPixmap(120, 80)
        pixmap.fill(QColor('#ffffff'))
        pin = screenshot.PinWindow(pixmap, QPoint(300, 300))
        self.addCleanup(pin.close)
        pin.show()
        return pin

    def test_pinned_image_can_be_annotated_and_baked_into_the_pixmap(self):
        pin = self.make_pin()
        pin.begin_edit()
        self.assertTrue(pin.editing)
        self.assertIsNotNone(pin._toolbar)
        pin._color, pin._width = QColor('#FF0000'), 4
        pin._tool = 'rect'
        _drag(pin, QPoint(10, 10), QPoint(100, 60))
        pin._tool = ''
        self.assertEqual(len(pin._items), 1)
        pin._undo()
        pin._redo()
        self.assertEqual(len(pin._items), 1)
        pin.end_edit(True)
        self.assertFalse(pin.editing)
        self.assertIsNone(pin._toolbar)
        image = pin._base.toImage()
        self.assertEqual(image.pixelColor(10, 35).red(), 255)
        self.assertEqual(image.pixelColor(10, 35).green(), 0)
        self.assertEqual(image.pixelColor(60, 35), QColor('#ffffff'))

    def test_discarding_pin_annotations_leaves_the_image_untouched(self):
        pin = self.make_pin()
        pin.begin_edit()
        pin._tool = 'line'
        _drag(pin, QPoint(0, 0), QPoint(100, 60))
        pin.end_edit(False)
        self.assertEqual(pin._base.toImage().pixelColor(50, 30), QColor('#ffffff'))

    def test_pin_editing_does_not_zoom_or_close_on_double_click_and_escape_finishes_editing(self):
        pin = self.make_pin()
        pin.begin_edit()
        size = pin.size()
        pin.wheelEvent(Mock(angleDelta=lambda: QPoint(0, 120), modifiers=lambda: Qt.NoModifier))
        self.assertEqual(pin.size(), size)
        _send(pin, QEvent.MouseButtonDblClick, QPoint(5, 5))
        self.assertTrue(pin.isVisible())
        QTest.keyClick(pin, Qt.Key_Escape)
        self.assertFalse(pin.editing)
        self.assertTrue(pin.isVisible())
        QTest.keyClick(pin, Qt.Key_Escape)
        self.assertFalse(pin.isVisible())

    def test_pin_copy_includes_unfinished_annotations(self):
        pin = self.make_pin()
        pin.begin_edit()
        pin._color, pin._width, pin._tool = QColor('#00FF00'), 6, 'line'
        _drag(pin, QPoint(0, 40), QPoint(119, 40))
        with patch.object(screenshot.QApplication, 'clipboard') as clipboard:
            pin._perform('copy')
        copied = clipboard.return_value.setPixmap.call_args.args[0].toImage()
        self.assertEqual(copied.pixelColor(60, 40).green(), 255)
        self.assertEqual(copied.pixelColor(60, 40).red(), 0)

    def test_pin_context_menu_offers_annotation(self):
        pin = self.make_pin()
        labels = []

        def fake_exec(menu, _pos):
            labels.extend(action.text() for action in menu.actions())

        with patch.object(screenshot, 'exec_menu', fake_exec):
            pin.contextMenuEvent(Mock(globalPos=lambda: QPoint(0, 0)))
        self.assertIn(screenshot.tr("标注"), labels)


if __name__ == '__main__':
    unittest.main()
