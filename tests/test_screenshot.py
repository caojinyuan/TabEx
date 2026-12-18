"""Screenshot overlay: selection geometry, annotation rendering and session guards."""

import os
import random
import unittest
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch

from PyQt5.QtCore import QEvent, QPoint, QPointF, QRect, Qt
from PyQt5.QtGui import QColor, QImage, QMouseEvent, QPainter, QPixmap
from PyQt5.QtTest import QTest
from PyQt5.QtWidgets import QApplication, QDialog, QPushButton

from tabexplorer import screenshot
from tabexplorer.hotkeys import _hotkey_bindings, _parse_hotkey, _validate_hotkey_bindings
from tabexplorer.scroll_capture import _ScrollStitcher


class _FakeScreen:
    def __init__(self, geometry, dpr):
        self._geometry, self._dpr = geometry, dpr

    def geometry(self):
        return self._geometry

    def availableGeometry(self):
        return self._geometry

    def devicePixelRatio(self):
        return self._dpr


def _send(widget, kind, pos, button=Qt.LeftButton, buttons=Qt.LeftButton):
    event = QMouseEvent(kind, QPointF(pos), QPointF(widget.mapToGlobal(pos)), button, buttons, Qt.NoModifier)
    QApplication.sendEvent(widget, event)


def _drag(widget, start, end):
    _send(widget, QEvent.MouseButtonPress, start)
    _send(widget, QEvent.MouseMove, QPoint((start.x() + end.x()) // 2, (start.y() + end.y()) // 2), Qt.NoButton)
    _send(widget, QEvent.MouseMove, end, Qt.NoButton)
    _send(widget, QEvent.MouseButtonRelease, end, Qt.LeftButton, Qt.NoButton)


def _scroll_page(width, height):
    page = QImage(width, height, QImage.Format_RGB32)
    colors = random.Random(42)
    painter = QPainter(page)
    for y in range(height):
        painter.fillRect(0, y, width, 1, QColor(colors.randrange(1 << 24) | 0xff000000))
    painter.end()
    return page


class ScreenshotTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def make_overlay(self, dpr=1.0, windows=()):
        geometry = QRect(100, 50, 400, 300)
        physical = QPixmap(round(400 * dpr), round(300 * dpr))
        physical.fill(QColor('#ffffff'))
        physical.setDevicePixelRatio(dpr)
        overlay = screenshot.ScreenshotOverlay(self, _FakeScreen(geometry, dpr), physical, list(windows))
        self.addCleanup(overlay.deleteLater)
        return overlay

    def notify(self, message, level='info'):
        self.messages.append(message)

    def setUp(self):
        self.messages = []

    def test_screen_map_converts_between_native_pixels_and_widget_coordinates(self):
        """150% 缩放且屏幕不在原点时，物理窗口矩形与叠加层逻辑坐标互相换算一致。"""
        mapping = screenshot._ScreenMap(QRect(1920, 0, 1280, 720), 1.5)
        self.assertEqual(mapping.rect_to_widget(QRect(1920 + 150, 30, 300, 150)), QRect(100, 20, 200, 100))
        self.assertEqual(mapping.point_to_physical(QPoint(100, 20)), (1920 + 150, 30))

    def test_screenshot_overlay_takes_modality_from_an_existing_dialog(self):
        settings = QDialog()
        settings.setWindowModality(Qt.ApplicationModal)
        settings.show()
        self.addCleanup(settings.close)
        self.app.processEvents()
        self.assertIs(self.app.activeModalWidget(), settings)

        overlay = self.make_overlay()
        overlay.show()
        self.app.processEvents()
        self.assertIs(self.app.activeModalWidget(), overlay)
        overlay.close()
        self.app.processEvents()
        self.assertIs(self.app.activeModalWidget(), settings)

    def test_drag_selection_matches_the_dragged_size_and_shows_toolbar(self):
        """拖拽 (20,30)→(220,130) 得到 200×100 的选区，并出现工具栏。"""
        overlay = self.make_overlay()
        _drag(overlay, QPoint(20, 30), QPoint(220, 130))
        self.assertEqual(overlay._sel, QRect(20, 30, 200, 100))
        self.assertIsNotNone(overlay._toolbar)

    def test_click_selects_the_detected_window_and_wheel_walks_the_hierarchy(self):
        """单击选中悬停的窗口矩形；滚轮在窗口与子控件层级间切换。"""
        windows = [(1, QRect(100 + 40, 50 + 40, 200, 150))]
        children = [QRect(100 + 60, 50 + 60, 80, 40)]
        overlay = self.make_overlay(windows=windows)
        with patch.object(screenshot, '_child_rects', return_value=children):
            _send(overlay, QEvent.MouseMove, QPoint(70, 70), Qt.NoButton, Qt.NoButton)
            self.assertEqual(overlay._chain, [QRect(0, 0, 400, 300), QRect(40, 40, 200, 150), QRect(60, 60, 80, 40)])
            self.assertEqual(overlay._chain_kinds, ['screen', 'window', 'control'])
            self.assertEqual(overlay._chain_index, 2)
            overlay._chain_index = 1
            _send(overlay, QEvent.MouseButtonPress, QPoint(70, 70))
            _send(overlay, QEvent.MouseButtonRelease, QPoint(70, 70), Qt.LeftButton, Qt.NoButton)
        self.assertEqual(overlay._sel, QRect(40, 40, 200, 150))

    def test_hover_auto_highlights_the_innermost_control_and_wheel_expands_outward(self):
        windows = [(1, QRect(100 + 40, 50 + 40, 200, 150))]
        children = [QRect(100 + 60, 50 + 60, 80, 40)]
        overlay = self.make_overlay(windows=windows)
        with patch.object(screenshot, '_child_rects', return_value=children):
            _send(overlay, QEvent.MouseMove, QPoint(70, 70), Qt.NoButton, Qt.NoButton)
            self.assertEqual(overlay._display_rect(), QRect(60, 60, 80, 40))
            overlay._step_level(-1)
            self.assertEqual(overlay._display_rect(), QRect(40, 40, 200, 150))
            overlay._step_level(-1)
            self.assertEqual(overlay._display_rect(), QRect(0, 0, 400, 300))
            overlay._step_level(-1)
            self.assertEqual(overlay._chain_index, 0)
            _send(overlay, QEvent.MouseButtonPress, QPoint(70, 70))
            _send(overlay, QEvent.MouseButtonRelease, QPoint(70, 70), Qt.LeftButton, Qt.NoButton)
        self.assertEqual(overlay._sel, QRect(0, 0, 400, 300))
        self.assertIsNotNone(overlay._toolbar)

    def test_fast_sweep_highlights_the_whole_screen_and_settles_back_to_the_control(self):
        windows = [(1, QRect(100 + 40, 50 + 40, 200, 150))]
        children = [QRect(100 + 60, 50 + 60, 80, 40)]
        overlay = self.make_overlay(windows=windows)
        clock = [100.0]
        with patch.object(screenshot, '_child_rects', return_value=children), \
                patch.object(screenshot.time, 'monotonic', side_effect=lambda: clock[0]):
            _send(overlay, QEvent.MouseMove, QPoint(10, 10), Qt.NoButton, Qt.NoButton)
            self.assertEqual(overlay._display_rect(), QRect(0, 0, 400, 300))
            clock[0] += 0.5
            _send(overlay, QEvent.MouseMove, QPoint(70, 70), Qt.NoButton, Qt.NoButton)
            self.assertFalse(overlay._fast_sweep)
            self.assertEqual(overlay._display_rect(), QRect(60, 60, 80, 40))
            clock[0] += 0.02
            _send(overlay, QEvent.MouseMove, QPoint(70 + 150, 70 + 100), Qt.NoButton, Qt.NoButton)
            self.assertTrue(overlay._fast_sweep)
            self.assertEqual(overlay._display_rect(), QRect(0, 0, 400, 300))
            _send(overlay, QEvent.MouseButtonPress, QPoint(220, 170))
            _send(overlay, QEvent.MouseButtonRelease, QPoint(220, 170), Qt.LeftButton, Qt.NoButton)
            self.assertEqual(overlay._sel, QRect(0, 0, 400, 300))
            overlay._reset_or_close()
            overlay._end_fast_sweep()
            self.assertFalse(overlay._fast_sweep)
            self.assertEqual(overlay._display_rect(), QRect(60, 60, 80, 40))

    def test_slow_movement_never_triggers_the_full_screen_highlight(self):
        windows = [(1, QRect(100 + 40, 50 + 40, 200, 150))]
        overlay = self.make_overlay(windows=windows)
        clock = [100.0]
        with patch.object(screenshot, '_child_rects', return_value=[]), \
                patch.object(screenshot.time, 'monotonic', side_effect=lambda: clock[0]):
            for x in range(60, 200, 10):
                _send(overlay, QEvent.MouseMove, QPoint(x, 70), Qt.NoButton, Qt.NoButton)
                clock[0] += 0.05
            self.assertFalse(overlay._fast_sweep)
            self.assertEqual(overlay._display_rect(), QRect(40, 40, 200, 150))

    def test_maximized_window_does_not_duplicate_the_screen_level(self):
        overlay = self.make_overlay(windows=[(1, QRect(100, 50, 400, 300))])
        with patch.object(screenshot, '_child_rects', return_value=[]):
            _send(overlay, QEvent.MouseMove, QPoint(70, 70), Qt.NoButton, Qt.NoButton)
        self.assertEqual(overlay._chain, [QRect(0, 0, 400, 300)])
        self.assertEqual(overlay._chain_index, 0)

    def test_ctrl_a_selects_the_whole_screen_and_arrows_nudge_the_selection(self):
        overlay = self.make_overlay()
        overlay.show()
        QTest.keyClick(overlay, Qt.Key_A, Qt.ControlModifier)
        self.assertEqual(overlay._sel, QRect(0, 0, 400, 300))
        self.assertIsNotNone(overlay._toolbar)
        overlay._reset_or_close()
        _drag(overlay, QPoint(20, 30), QPoint(120, 130))
        QTest.keyClick(overlay, Qt.Key_Right)
        QTest.keyClick(overlay, Qt.Key_Down, Qt.ShiftModifier)
        self.assertEqual(overlay._sel, QRect(21, 40, 100, 100))
        overlay.close()

    def test_arrow_keys_change_hover_level_before_selecting(self):
        windows = [(1, QRect(100 + 40, 50 + 40, 200, 150))]
        overlay = self.make_overlay(windows=windows)
        overlay.show()
        with patch.object(screenshot, '_child_rects', return_value=[]):
            _send(overlay, QEvent.MouseMove, QPoint(70, 70), Qt.NoButton, Qt.NoButton)
            QTest.keyClick(overlay, Qt.Key_Up)
            self.assertEqual(overlay._display_rect(), QRect(0, 0, 400, 300))
            QTest.keyClick(overlay, Qt.Key_Down)
            self.assertEqual(overlay._display_rect(), QRect(40, 40, 200, 150))
        overlay.close()

    def test_render_result_uses_physical_pixels_and_burns_annotations(self):
        """125% 缩放下输出为物理像素尺寸，矩形标注边框被烧录进图片。"""
        overlay = self.make_overlay(dpr=1.25)
        _drag(overlay, QPoint(40, 40), QPoint(240, 140))
        overlay._tool, overlay._color, overlay._width = 'rect', QColor('#FF0000'), 4
        _drag(overlay, QPoint(60, 60), QPoint(160, 120))
        image = overlay.render_result().toImage()
        self.assertEqual((image.width(), image.height()), (250, 125))
        self.assertEqual(image.pixelColor(125, 80), QColor('#ffffff'))
        edge = image.pixelColor(round(20 * 1.25), 50)
        self.assertEqual((edge.red(), edge.green(), edge.blue()), (255, 0, 0))

    def test_screenshot_history_is_persistent_and_copyable(self):
        """历史图库保留多张截图，并可将选中历史重新复制到剪贴板。"""
        with TemporaryDirectory() as directory:
            store = screenshot.ScreenshotHistoryStore(directory)
            first = QPixmap(24, 16)
            first.fill(QColor('#ff0000'))
            second = QPixmap(24, 16)
            second.fill(QColor('#00ff00'))
            first_path, second_path = store.add(first), store.add(second)
            os.utime(first_path, (1, 1))
            os.utime(second_path, (1, 1))

            entries = store.entries()
            self.assertEqual(len(entries), 2)
            self.assertTrue(all(os.path.isfile(path) for path, _stamp in entries))
            self.assertEqual({path for path, _stamp in entries}, {first_path, second_path})

            dialog = screenshot.ScreenshotHistoryDialog(store)
            clipboard = Mock()
            with patch.object(screenshot.QApplication, 'clipboard', return_value=clipboard):
                dialog.copy_selected()
            copied = clipboard.setPixmap.call_args.args[0]
            self.assertEqual(copied.toImage().pixelColor(0, 0), QColor('#00ff00'))
            self.assertEqual(len(store.entries()), 2)
            dialog.close()

    def test_history_cleanup_respects_default_custom_and_never_retention(self):
        with TemporaryDirectory() as directory:
            config = {}
            store = screenshot.ScreenshotHistoryStore(directory, config)
            image = QPixmap(2, 2)
            image.fill(QColor('#ff0000'))
            old, boundary, recent = (store.add(image) for _ in range(3))
            unrelated = os.path.join(directory, 'other.png')
            self.assertTrue(image.save(unrelated))
            now = 1700000000
            for path, age in ((old, 4), (boundary, 3), (recent, 2), (unrelated, 10)):
                os.utime(path, (now - age * 86400, now - age * 86400))
            with patch.object(screenshot.time, 'time', return_value=now):
                store.cleanup()
                self.assertFalse(os.path.exists(old))
                self.assertTrue(os.path.exists(boundary))
                self.assertTrue(os.path.exists(recent))
                self.assertTrue(os.path.exists(unrelated))
                config['screenshot_history_retention_days'] = 0
                store.cleanup()
                self.assertTrue(os.path.exists(boundary))
                config['screenshot_history_retention_days'] = 1
                store.cleanup()
                self.assertFalse(os.path.exists(boundary))
                self.assertFalse(os.path.exists(recent))
                self.assertTrue(os.path.exists(unrelated))

    def test_history_cleanup_failure_is_reported_without_losing_new_screenshot(self):
        with TemporaryDirectory() as directory:
            controller = screenshot.ScreenshotController(self.notify)
            self.addCleanup(controller.shutdown)
            controller._history_store = screenshot.ScreenshotHistoryStore(directory)
            image = QPixmap(2, 2)
            image.fill(QColor('#ff0000'))
            with patch.object(controller._history_store, 'cleanup', side_effect=PermissionError('denied')):
                path = controller.remember(image)
            self.assertTrue(os.path.isfile(path))
            self.assertTrue(any('denied' in message for message in self.messages))

    def test_controller_cleans_on_startup_and_periodically_using_current_settings(self):
        with TemporaryDirectory() as directory:
            config = {'screenshot_history_retention_days': 3}
            store = screenshot.ScreenshotHistoryStore(directory, config)
            image = QPixmap(2, 2)
            image.fill(QColor('#ff0000'))
            path = store.add(image)
            os.utime(path, (1, 1))
            with patch.object(screenshot, 'ScreenshotHistoryStore', return_value=store):
                controller = screenshot.ScreenshotController(self.notify)
            self.addCleanup(controller.shutdown)
            self.app.processEvents()
            self.assertFalse(os.path.exists(path))
            path = store.add(image)
            os.utime(path, (1, 1))
            config['screenshot_history_retention_days'] = 0
            controller._history_cleanup_timer.timeout.emit()
            self.assertTrue(os.path.exists(path))
            config['screenshot_history_retention_days'] = 3
            controller._history_cleanup_timer.timeout.emit()
            self.assertFalse(os.path.exists(path))

    def test_invalid_retention_does_not_delete_history(self):
        with TemporaryDirectory() as directory:
            store = screenshot.ScreenshotHistoryStore(directory, {'screenshot_history_retention_days': -1})
            image = QPixmap(2, 2)
            image.fill(QColor('#ff0000'))
            path = store.add(image)
            os.utime(path, (1, 1))
            with self.assertRaises(ValueError):
                store.cleanup()
            self.assertTrue(os.path.exists(path))

    def test_retention_settings_are_saved_and_used_by_existing_store(self):
        from PyQt5.QtWidgets import QWidget
        from tabexplorer.persistence import ConfigStore
        from tabexplorer.settings import SettingsDialog

        with TemporaryDirectory() as directory, patch.dict(os.environ, TABEX_DATA_DIR=directory):
            config_store = ConfigStore(os.path.join(directory, 'settings.json'))
            owner = QWidget()
            owner.config = config_store.load()
            owner.save_config = lambda: config_store.save(owner.config)
            owner.apply_tortoisegit_buttons_config = Mock()
            owner.setup_shortcuts = Mock()
            store = screenshot.ScreenshotHistoryStore(directory, owner.config)
            with patch.object(SettingsDialog, '_is_auto_startup_enabled', return_value=False), \
                    patch.object(SettingsDialog, '_startup_target_mismatch', return_value=''):
                dialog = SettingsDialog(owner.config, owner)
                self.assertEqual(dialog.screenshot_retention_spin.value(), 3)
                dialog.screenshot_retention_spin.setValue(0)
                dialog.accept()
                self.assertEqual(store.retention_days(), 0)
                self.assertEqual(config_store.load()['screenshot_history_retention_days'], 0)
                dialog.deleteLater()
                dialog = SettingsDialog(owner.config, owner)
                self.assertEqual(dialog.screenshot_retention_spin.value(), 0)
                dialog.screenshot_retention_spin.setValue(14)
                dialog.accept()
                self.assertEqual(store.retention_days(), 14)
                self.assertEqual(config_store.load()['screenshot_history_retention_days'], 14)
                dialog.deleteLater()
            owner.deleteLater()

    def test_overlay_records_screenshot_when_copied(self):
        """完成截图复制时自动写入历史图库。"""
        controller = Mock()
        overlay = self.make_overlay()
        overlay._controller = controller
        overlay._sel = QRect(20, 20, 80, 60)
        with patch.object(screenshot.QApplication, 'clipboard') as clipboard:
            overlay._perform('copy')
        controller.remember.assert_called_once()
        clipboard.return_value.setPixmap.assert_called_once()

    def test_default_save_button_writes_history_and_copies_path(self):
        with TemporaryDirectory() as directory:
            controller = screenshot.ScreenshotController(self.notify)
            self.addCleanup(controller.shutdown)
            controller._history_store = screenshot.ScreenshotHistoryStore(directory)
            overlay = self.make_overlay()
            overlay._controller = controller
            _drag(overlay, QPoint(20, 20), QPoint(100, 80))
            overlay._tool, overlay._color, overlay._width = 'rect', QColor('#ff0000'), 4
            _drag(overlay, QPoint(30, 30), QPoint(60, 60))
            with patch.object(screenshot.QApplication, 'clipboard') as clipboard, \
                    patch.object(screenshot, 'save_pixmap_dialog') as dialog:
                overlay._toolbar._action_buttons['save_default'].click()
            entries = controller._history_store.entries()
            self.assertEqual(len(entries), 1)
            path = entries[0][0]
            self.assertTrue(os.path.isabs(path))
            clipboard.return_value.setText.assert_called_once_with(path)
            clipboard.return_value.setPixmap.assert_not_called()
            dialog.assert_not_called()
            self.assertEqual(QPixmap(path).toImage().pixelColor(10, 20), QColor('#ff0000'))
            self.assertIn(path, self.messages[-1])

    def test_default_save_failure_keeps_selection_and_clipboard(self):
        controller = Mock()
        controller.remember.side_effect = PermissionError('denied')
        overlay = self.make_overlay()
        overlay._controller = controller
        overlay._sel = QRect(20, 20, 80, 60)
        overlay.show()
        with patch.object(screenshot.QApplication, 'clipboard') as clipboard:
            overlay._perform('save_default')
        clipboard.assert_not_called()
        self.assertTrue(overlay.isVisible())
        self.assertEqual(overlay._sel, QRect(20, 20, 80, 60))
        controller.notify.assert_called_once()
        self.assertIn('denied', controller.notify.call_args.args[0])
        self.assertEqual(controller.notify.call_args.args[1], 'warning')

    def test_history_delete_requires_confirmation_and_preserves_other_images(self):
        with TemporaryDirectory() as directory:
            store = screenshot.ScreenshotHistoryStore(directory)
            image = QPixmap(24, 16)
            image.fill(QColor('#ff0000'))
            paths = {store.add(image), store.add(image)}
            dialog = screenshot.ScreenshotHistoryDialog(store)
            self.addCleanup(dialog.deleteLater)
            selected = dialog.list.currentItem().data(Qt.UserRole)
            with patch.object(screenshot.QMessageBox, 'question', return_value=screenshot.QMessageBox.No):
                dialog.delete_button.click()
            self.assertEqual({path for path, _stamp in store.entries()}, paths)
            with patch.object(screenshot.QMessageBox, 'question', return_value=screenshot.QMessageBox.Yes):
                dialog.delete_button.click()
                self.assertFalse(os.path.exists(selected))
                self.assertEqual({path for path, _stamp in store.entries()}, paths - {selected})
                self.assertEqual(dialog.list.count(), 1)
                dialog.delete_button.click()
            self.assertEqual(store.entries(), [])
            self.assertTrue(dialog.preview.pixmap() is None or dialog.preview.pixmap().isNull())
            self.assertFalse(dialog.copy_button.isEnabled())
            self.assertFalse(dialog.delete_button.isEnabled())

    def test_history_delete_failure_keeps_image_and_shows_error(self):
        with TemporaryDirectory() as directory:
            store = screenshot.ScreenshotHistoryStore(directory)
            image = QPixmap(24, 16)
            image.fill(QColor('#ff0000'))
            path = store.add(image)
            dialog = screenshot.ScreenshotHistoryDialog(store)
            self.addCleanup(dialog.deleteLater)
            with patch.object(screenshot.QMessageBox, 'question', return_value=screenshot.QMessageBox.Yes), \
                    patch.object(store, 'remove', side_effect=PermissionError('access denied')):
                dialog.delete_button.click()
            self.assertTrue(os.path.isfile(path))
            self.assertEqual(dialog.list.count(), 1)
            self.assertIn('access denied', dialog.status.text())

    def test_history_clear_requires_confirmation_and_removes_all_images(self):
        with TemporaryDirectory() as directory:
            store = screenshot.ScreenshotHistoryStore(directory)
            image = QPixmap(24, 16)
            image.fill(QColor('#ff0000'))
            paths = {store.add(image), store.add(image)}
            dialog = screenshot.ScreenshotHistoryDialog(store)
            self.addCleanup(dialog.deleteLater)

            with patch.object(screenshot.QMessageBox, 'question', return_value=screenshot.QMessageBox.No):
                dialog.clear_button.click()
            self.assertEqual({path for path, _stamp in store.entries()}, paths)

            with patch.object(screenshot.QMessageBox, 'question', return_value=screenshot.QMessageBox.Yes):
                dialog.clear_button.click()
            self.assertEqual(store.entries(), [])
            self.assertTrue(all(not os.path.exists(path) for path in paths))
            self.assertEqual(dialog.list.count(), 0)
            self.assertFalse(dialog.clear_button.isEnabled())
            self.assertFalse(dialog.copy_button.isEnabled())
            self.assertFalse(dialog.delete_button.isEnabled())

    def test_history_clear_failure_keeps_image_and_shows_error(self):
        with TemporaryDirectory() as directory:
            store = screenshot.ScreenshotHistoryStore(directory)
            image = QPixmap(24, 16)
            image.fill(QColor('#ff0000'))
            path = store.add(image)
            dialog = screenshot.ScreenshotHistoryDialog(store)
            self.addCleanup(dialog.deleteLater)
            with patch.object(screenshot.QMessageBox, 'question', return_value=screenshot.QMessageBox.Yes), \
                    patch.object(store, 'remove', side_effect=PermissionError('access denied')):
                dialog.clear_button.click()
            self.assertTrue(os.path.isfile(path))
            self.assertEqual(dialog.list.count(), 1)
            self.assertIn('access denied', dialog.status.text())

    def test_screenshot_toolbar_opens_history_gallery(self):
        """截图工具栏的历史入口打开图库，且不结束当前截图会话。"""
        controller = Mock()
        overlay = self.make_overlay()
        overlay._controller = controller
        overlay.show()
        overlay._perform('history')
        controller.show_history.assert_called_once_with(overlay)
        self.assertTrue(overlay.isVisible())

    def test_scroll_stitcher_prepends_and_appends_without_repeating_rows(self):
        page = _scroll_page(160, 400)
        stitcher = _ScrollStitcher()
        for offset in (120, 155, 155, 95, 55, 110, 150, 195):
            self.assertEqual(stitcher.add(page.copy(0, offset, 160, 120)), 'ready')
        self.assertEqual(stitcher.render().toImage(), page.copy(0, 55, 160, 260))

    def test_scroll_stitcher_rejects_jumps_and_recovers_at_the_last_overlap(self):
        page = _scroll_page(160, 400)
        stitcher = _ScrollStitcher()
        stitcher.add(page.copy(0, 0, 160, 120))
        # 20 matching rows are insufficient to safely bridge an overscroll.
        self.assertEqual(stitcher.add(page.copy(0, 100, 160, 120)), 'unmatched')
        self.assertEqual(stitcher.render().toImage(), page.copy(0, 0, 160, 120))
        self.assertEqual(stitcher.add(page.copy(0, 65, 160, 120)), 'ready')
        self.assertEqual(stitcher.render().toImage(), page.copy(0, 0, 160, 185))

    def test_scroll_stitcher_keeps_fixed_spreadsheet_bars_only_once(self):
        width, header_height, footer_height = 320, 12, 24
        sheet = _scroll_page(width, 550)
        header = QImage(width, header_height, QImage.Format_RGB32)
        header.fill(QColor('#264864'))
        footer = QImage(width, footer_height, QImage.Format_RGB32)
        footer.fill(QColor('#e8e8e8'))
        painter = QPainter(footer)
        painter.fillRect(10, 4, 45, 16, Qt.white)
        painter.fillRect(180, 10, 105, 4, QColor('#686868'))
        painter.end()

        def viewport(offset, height):
            image = QImage(width, header_height + height + footer_height, QImage.Format_RGB32)
            painter = QPainter(image)
            painter.drawImage(0, 0, header)
            painter.drawImage(0, header_height, sheet.copy(0, offset, width, height))
            painter.drawImage(0, header_height + height, footer)
            painter.end()
            return image

        for body_height in (160, 380):
            with self.subTest(body_height=body_height):
                stitcher = _ScrollStitcher()
                for offset in (50, 86, 122, 82, 30, 0, 40, 100):
                    self.assertEqual(stitcher.add(viewport(offset, body_height)), 'ready')
                self.assertEqual(stitcher.render().toImage(), viewport(0, 122 + body_height))

    def test_scroll_stitcher_does_not_guess_between_repeated_page_sections(self):
        tile = _scroll_page(160, 45)
        page = QImage(160, 180, QImage.Format_RGB32)
        painter = QPainter(page)
        for y in range(0, page.height(), tile.height()):
            painter.drawImage(0, y, tile)
        painter.end()
        stitcher = _ScrollStitcher()
        stitcher.add(page.copy(0, 0, 160, 120))
        # A 5px downshift and a 40px upshift both look correct.
        self.assertEqual(stitcher.add(page.copy(0, 5, 160, 120)), 'unmatched')
        self.assertEqual(stitcher.render().toImage(), page.copy(0, 0, 160, 120))

    def test_scroll_toolbar_copies_live_long_image_at_physical_resolution(self):
        overlay = self.make_overlay(dpr=1.25)
        controller = Mock()
        overlay._controller = controller
        overlay.show()
        _drag(overlay, QPoint(20, 50), QPoint(148, 150))
        page = _scroll_page(160, 220)
        shots = []
        for offset in (40, 0, 57, 88):
            shot = QPixmap(500, 375)
            shot.fill(Qt.black)
            painter = QPainter(shot)
            painter.drawImage(25, 62, page.copy(0, offset, 160, 125))
            painter.end()
            shot.setDevicePixelRatio(1.25)
            shots.append(shot)
        overlay._screen.grabWindow = Mock(side_effect=shots)

        with patch.object(screenshot.QApplication, 'clipboard') as clipboard:
            overlay._toolbar._action_buttons['scroll'].click()
            panel = overlay._scroll_capture
            self.assertFalse(overlay.isVisible())
            self.assertTrue(panel.isVisible())
            selection = overlay._sel.translated(overlay._map.geometry.topLeft())
            self.assertFalse(panel.geometry().intersects(selection))
            outline = panel._outline
            self.assertTrue(outline.isVisible())
            self.assertTrue(outline.windowFlags() & Qt.WindowTransparentForInput)
            border = outline.grab().toImage()
            inside = selection.translated(-outline.geometry().topLeft())
            clear = QImage(inside.size(), border.format())
            clear.fill(Qt.transparent)
            self.assertEqual(border.copy(inside), clear)
            for point in (QPoint(0, border.height() // 2), QPoint(border.width() - 1, border.height() // 2),
                          QPoint(border.width() // 2, 0), QPoint(border.width() // 2, border.height() - 1)):
                self.assertEqual(border.pixelColor(point), screenshot.ACCENT)
            self.assertTrue(panel._timer.isActive())
            for _ in range(3):
                panel._timer.timeout.emit()
            self.assertTrue(outline.isVisible())
            panel._export_buttons[0].click()  # Includes the last frame before exporting.
            self.assertFalse(panel.isVisible())
            self.assertFalse(outline.isVisible())
            self.assertFalse(panel._timer.isActive())
        result = clipboard.return_value.setPixmap.call_args.args[0]
        self.assertEqual(result.devicePixelRatio(), 1)
        self.assertEqual(result.toImage(), page.copy(0, 0, 160, 213))
        controller.remember.assert_called_once_with(result)

    def test_cancelling_scroll_save_resumes_and_cancelling_capture_restores_selection(self):
        overlay = self.make_overlay()
        controller = Mock()
        overlay._controller = controller
        overlay._screen.grabWindow = Mock(return_value=overlay._shot)
        overlay.show()
        _drag(overlay, QPoint(20, 50), QPoint(200, 150))
        overlay._toolbar._action_buttons['scroll'].click()
        panel = overlay._scroll_capture
        panel._timer.timeout.emit()

        def cancel_save(_pixmap):
            self.assertFalse(panel._outline.isVisible())
            return None

        with patch.object(screenshot, 'save_pixmap_dialog', side_effect=cancel_save):
            panel._export_buttons[1].click()
        self.assertTrue(panel.isVisible())
        self.assertTrue(panel._outline.isVisible())
        self.assertTrue(panel._timer.isActive())
        cancel = next(button for button in panel.findChildren(QPushButton) if button.text() == screenshot.tr("取消"))
        cancel.click()
        self.assertFalse(panel._timer.isActive())
        self.assertFalse(panel._outline.isVisible())
        self.assertTrue(overlay.isVisible())
        self.assertEqual(overlay._sel, QRect(20, 50, 180, 100))
        controller.remember.assert_not_called()

    def test_undo_removes_last_annotation_and_numbers_stay_sequential(self):
        """序号标注依次编号；撤销后下一个序号顺延回收的编号。"""
        overlay = self.make_overlay()
        _drag(overlay, QPoint(10, 10), QPoint(200, 200))
        overlay._tool = 'number'
        for x in (30, 60, 90):
            _send(overlay, QEvent.MouseButtonPress, QPoint(x, 100))
            _send(overlay, QEvent.MouseButtonRelease, QPoint(x, 100), Qt.LeftButton, Qt.NoButton)
        self.assertEqual([item.number for item in overlay._items], [1, 2, 3])
        overlay._undo()
        _send(overlay, QEvent.MouseButtonPress, QPoint(120, 100))
        _send(overlay, QEvent.MouseButtonRelease, QPoint(120, 100), Qt.LeftButton, Qt.NoButton)
        self.assertEqual([item.number for item in overlay._items], [1, 2, 3])

    def test_mosaic_pixelates_only_the_brushed_area(self):
        """马赛克只改变笔刷经过的区域，选区其余像素保持原样。"""
        overlay = self.make_overlay()
        pixmap = overlay._shot
        from PyQt5.QtGui import QPainter
        painter = QPainter(pixmap)
        painter.fillRect(0, 0, 205, 300, QColor('#000000'))
        painter.end()
        overlay._image = pixmap.toImage()
        _drag(overlay, QPoint(0, 0), QPoint(400, 300))
        overlay._tool, overlay._width = 'mosaic', 2
        _drag(overlay, QPoint(190, 150), QPoint(210, 150))
        image = overlay.render_result().toImage()
        self.assertEqual(image.pixelColor(20, 20), QColor('#000000'))
        self.assertEqual(image.pixelColor(380, 20), QColor('#ffffff'))
        blended = image.pixelColor(204, 150)
        self.assertTrue(0 < blended.red() < 255, blended.name())

    def test_right_click_resets_selection_then_closes(self):
        """右键先清除选区与标注，再次右键退出截图。"""
        overlay = self.make_overlay()
        closed = []
        overlay.closed.connect(lambda: closed.append(True))
        _drag(overlay, QPoint(10, 10), QPoint(100, 100))
        _send(overlay, QEvent.MouseButtonPress, QPoint(50, 50), Qt.RightButton, Qt.RightButton)
        self.assertIsNone(overlay._sel)
        self.assertEqual(closed, [])
        _send(overlay, QEvent.MouseButtonPress, QPoint(50, 50), Qt.RightButton, Qt.RightButton)
        self.assertEqual(closed, [True])

    def test_default_screenshot_hotkey_is_valid_and_global_capable(self):
        """默认截图键可解析、不与其他命令冲突，且带修饰键以便注册为全局热键。"""
        bindings = _hotkey_bindings({})
        self.assertEqual(_validate_hotkey_bindings(bindings), [])
        ctrl, shift, alt, _vk = _parse_hotkey(bindings['screenshot'])
        self.assertTrue(ctrl or shift or alt)

    def test_hotkey_registrations_are_independent_per_controller(self):
        """一个控制器注销热键不会释放另一个控制器的注册（各自使用独立的热键 ID）。"""
        first, second, probe = (screenshot._GlobalHotkey(lambda: None) for _ in range(3))
        combo = (True, True, True, 0x7B)  # Ctrl+Shift+Alt+F12
        self.addCleanup(lambda: [item.unregister() for item in (first, second, probe)])
        self.assertTrue(first.register(*combo))
        self.assertFalse(second.register(*combo))
        second.unregister()
        self.assertFalse(probe.register(*combo))
        first.unregister()
        self.assertTrue(probe.register(*combo))

    def test_controller_ignores_a_second_start_while_a_session_is_pending(self):
        """热键与菜单同时触发时只会开启一个截图会话。"""
        controller = screenshot.ScreenshotController(self.notify)
        starts = []
        with patch.object(controller, '_start_now', side_effect=lambda: (starts.append(1), setattr(controller, '_pending', False))):
            controller.start(0)
            controller.start(0)
            self.app.processEvents()
            self.app.processEvents()
        self.assertEqual(starts, [1])
        controller.shutdown()


if __name__ == '__main__':
    unittest.main()
