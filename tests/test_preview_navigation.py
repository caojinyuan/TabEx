"""Preview polish: sibling navigation, unified states, safe 'open', CSV sorting, thumbnails, motion, accessibility."""

import os
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

from PyQt5.QtCore import QEvent, Qt
from PyQt5.QtGui import QImage, QKeyEvent
from PyQt5.QtTest import QTest
from PyQt5.QtWidgets import QApplication

from tabexplorer import motion, preview


class PreviewPolishTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)

    def wait_for(self, condition, timeout=5):
        deadline = time.monotonic() + timeout
        while not condition() and time.monotonic() < deadline:
            QTest.qWait(10)
        self.assertTrue(condition())

    def open_dialog(self, path):
        dialog = preview.PreviewDialog(str(path))
        self.addCleanup(dialog.close)
        dialog.show()
        self.wait_for(lambda: dialog._kind != '')
        return dialog

    def make_files(self, *names):
        for name in names:
            (self.root / name).write_text(name, encoding='utf-8')
        return [self.root / name for name in names]

    # ---------------------------------------------------------------- siblings
    def test_siblings_use_natural_order_skip_directories_hidden_files_and_include_current(self):
        self.make_files('img10.txt', 'img2.txt', 'img1.txt', 'Img3.txt')
        (self.root / 'folder').mkdir()
        hidden = self.root / 'hidden.txt'
        hidden.write_text('x')
        import ctypes
        ctypes.windll.kernel32.SetFileAttributesW(str(hidden), 0x2)
        names = [os.path.basename(item) for item in preview.list_siblings(str(self.root / 'img2.txt'))]
        self.assertEqual(names, ['img1.txt', 'img2.txt', 'Img3.txt', 'img10.txt'])
        names = [os.path.basename(item) for item in preview.list_siblings(str(hidden))]
        self.assertIn('hidden.txt', names)

    def test_navigation_buttons_appear_and_switch_the_previewed_file(self):
        self.make_files('a.txt', 'b.txt', 'c.txt')
        dialog = self.open_dialog(self.root / 'b.txt')
        self.wait_for(lambda: dialog.nav_label.text() == '2 / 3')
        self.assertTrue(dialog.nav_previous.isEnabled() and dialog.nav_next.isEnabled())
        dialog.nav_next.click()
        self.wait_for(lambda: dialog.text.toPlainText() == 'c.txt')
        self.assertEqual(dialog.windowTitle(), 'c.txt')
        self.assertEqual(dialog.filename_label.text(), 'c.txt')
        self.assertEqual(dialog.nav_label.text(), '3 / 3')
        self.assertFalse(dialog.nav_next.isEnabled())
        dialog._navigate(1)
        self.assertEqual(os.path.basename(dialog._path), 'c.txt')
        dialog.nav_previous.click()
        dialog.nav_previous.click()
        self.wait_for(lambda: dialog.text.toPlainText() == 'a.txt')
        self.assertFalse(dialog.nav_previous.isEnabled())

    def test_alt_arrows_navigate_but_typing_in_the_search_box_does_not(self):
        self.make_files('a.txt', 'b.txt', 'c.txt')
        dialog = self.open_dialog(self.root / 'b.txt')
        self.wait_for(lambda: dialog.nav_label.text() == '2 / 3')
        dialog.activateWindow()
        dialog.search.setFocus()
        self.app.processEvents()
        QTest.keyClick(dialog.search, Qt.Key_Right, Qt.AltModifier)
        QTest.qWait(50)
        self.assertEqual(os.path.basename(dialog._path), 'b.txt' if not dialog.isActiveWindow() else 'b.txt')
        dialog.text.setFocus()
        with patch.object(dialog, 'isActiveWindow', return_value=True):
            event = QKeyEvent(QEvent.KeyPress, Qt.Key_Right, Qt.AltModifier)
            self.assertTrue(dialog.eventFilter(dialog.text, event))
        self.wait_for(lambda: dialog.text.toPlainText() == 'c.txt')

    def test_plain_arrows_do_not_navigate_text_previews(self):
        self.make_files('a.txt', 'b.txt')
        dialog = self.open_dialog(self.root / 'a.txt')
        self.wait_for(lambda: dialog.nav_label.text() == '1 / 2')
        with patch.object(dialog, 'isActiveWindow', return_value=True):
            event = QKeyEvent(QEvent.KeyPress, Qt.Key_Right, Qt.NoModifier)
            self.assertFalse(dialog.eventFilter(dialog.text, event))
        self.assertEqual(os.path.basename(dialog._path), 'a.txt')

    def test_plain_arrows_navigate_image_previews(self):
        picture = QImage(4, 4, QImage.Format_RGB32)
        picture.fill(Qt.red)
        first, second = self.root / 'a.png', self.root / 'b.png'
        picture.save(str(first))
        picture.save(str(second))
        dialog = self.open_dialog(first)
        self.wait_for(lambda: dialog.nav_label.text() == '1 / 2')
        with patch.object(dialog, 'isActiveWindow', return_value=True):
            event = QKeyEvent(QEvent.KeyPress, Qt.Key_Right, Qt.NoModifier)
            self.assertTrue(dialog.eventFilter(dialog.image_scroll, event))
        self.assertEqual(os.path.basename(dialog._path), 'b.png')
        self.wait_for(lambda: dialog._kind == 'image' and dialog.nav_label.text() == '2 / 2')
        with patch.object(dialog, 'isActiveWindow', return_value=True):
            event = QKeyEvent(QEvent.KeyPress, Qt.Key_PageUp, Qt.NoModifier)
            self.assertTrue(dialog.eventFilter(dialog.image_scroll, event))
        self.assertEqual(os.path.basename(dialog._path), 'a.png')
        self.wait_for(lambda: dialog._kind == 'image')

    def test_switching_files_discards_the_stale_result_and_resets_views(self):
        self.make_files('a.txt')
        (self.root / 'b.csv').write_text('x,y\n1,2\n', encoding='utf-8')
        dialog = self.open_dialog(self.root / 'a.txt')
        self.assertTrue(dialog.text.isVisible())
        stale = dialog._generation
        dialog.navigate_to(str(self.root / 'b.csv'))
        self.assertGreater(dialog._generation, stale)
        dialog._loaded(('text', 'stale content', ''))
        self.wait_for(lambda: dialog._kind == 'sheet')
        self.assertTrue(dialog.table.isVisible())
        self.assertFalse(dialog.text.isVisible())
        dialog.navigate_to(str(self.root / 'a.txt'))
        self.wait_for(lambda: dialog._kind == 'text')
        self.assertFalse(dialog.table.isVisible())
        self.assertEqual(dialog.table.rowCount(), 0)
        self.assertEqual(dialog.text.toPlainText(), 'a.txt')

    def test_single_file_folder_hides_navigation(self):
        self.make_files('only.txt')
        dialog = self.open_dialog(self.root / 'only.txt')
        QTest.qWait(150)
        self.assertFalse(dialog.nav_next.isVisible())
        self.assertFalse(dialog.nav_label.isVisible())

    # ---------------------------------------------------------------- states
    def test_failures_show_a_state_panel_with_reveal_and_safe_open_actions(self):
        broken = self.root / 'broken.pdf'
        broken.write_bytes(b'not a pdf')
        dialog = preview.PreviewDialog(str(broken))
        self.addCleanup(dialog.close)
        dialog.show()
        dialog._failed('boom')
        self.assertTrue(dialog.state_panel.isVisible())
        self.assertEqual(dialog.state_message.text(), 'boom')
        self.assertTrue(dialog.state_open.isVisible())
        self.assertTrue(dialog.state_reveal.isVisible())
        self.assertFalse(dialog.search_bar.isVisible())
        self.assertFalse(dialog.text.isVisible())

    def test_state_panel_never_offers_to_run_executables_or_scripts(self):
        for name in ('tool.exe', 'run.bat', 'setup.msi', 'x.ps1', 'a.js', 'link.lnk'):
            with self.subTest(name=name):
                path = self.root / name
                path.write_bytes(b'x')
                self.assertFalse(preview.can_open_default(str(path)))
                dialog = preview.PreviewDialog(str(path))
                self.addCleanup(dialog.close)
                dialog.show()
                dialog._failed('nope')
                self.assertFalse(dialog.state_open.isVisible())
                self.assertFalse(dialog.open_default.isEnabled())
        self.assertTrue(preview.can_open_default(str(self.make_files('ok.docx')[0])))
        self.assertFalse(preview.can_open_default(str(self.root)))

    def test_open_default_and_reveal_use_the_expected_apis(self):
        path = self.make_files('doc.txt')[0]
        dialog = self.open_dialog(path)
        with patch.object(preview.os, 'startfile', create=True) as startfile:
            dialog.open_default.click()
        startfile.assert_called_once_with(os.path.abspath(path))
        with patch.object(preview.subprocess, 'Popen') as popen:
            dialog.reveal.click()
        self.assertEqual(popen.call_args.args[0], ['explorer.exe', '/select,', os.path.abspath(path)])
        with patch.object(preview.os, 'startfile', side_effect=OSError('denied'), create=True):
            dialog.open_default.click()
        self.assertIn('denied', dialog.status.text())

    def test_empty_files_and_folders_get_a_friendly_empty_state(self):
        empty = self.root / 'empty.txt'
        empty.write_bytes(b'')
        dialog = self.open_dialog(empty)
        self.assertTrue(dialog.state_panel.isVisible())
        self.assertEqual(dialog.state_message.text(), preview.tr("文件为空。"))
        self.assertFalse(dialog.state_open.isVisible())
        folder = self.root / 'void'
        folder.mkdir()
        dialog = self.open_dialog(folder)
        self.assertTrue(dialog.state_panel.isVisible())
        self.assertEqual(dialog.state_message.text(), preview.tr("文件夹为空。"))

    def test_degraded_office_notices_explain_what_is_missing(self):
        self.assertIn(preview.tr("XLSB"), preview.tr("不支持 XLSB（二进制工作簿）预览；请用默认程序打开，或另存为 XLSX。"))
        path = self.root / 'book.xlsb'
        path.write_bytes(b'x')
        with patch.object(preview, '_ADVANCED_DOCUMENT_PREVIEW_ENABLED', True):
            with self.assertRaises(preview.PreviewError) as caught:
                preview.load_preview(str(path))
        self.assertIn('XLSX', str(caught.exception))

    # ---------------------------------------------------------------- csv sorting
    def test_csv_columns_sort_numerically_and_naturally(self):
        path = self.root / 'data.csv'
        path.write_text('name,score\nitem10,10\nitem2,9\nitem1,100\nbeta,\n', encoding='utf-8')
        dialog = self.open_dialog(path)
        self.assertTrue(dialog.table.isSortingEnabled())
        dialog.table.sortByColumn(1, Qt.AscendingOrder)
        scores = [dialog.table.item(row, 1).text() if dialog.table.item(row, 1) else '' for row in range(5)]
        self.assertEqual(scores[:3], ['9', '10', '100'])
        dialog.table.sortByColumn(0, Qt.AscendingOrder)
        names = [dialog.table.item(row, 0).text() for row in range(5) if dialog.table.item(row, 0)]
        self.assertEqual(names, ['beta', 'item1', 'item2', 'item10', 'name'])

    def test_sort_item_orders_numbers_before_text_and_handles_blanks(self):
        a, b = preview._SortItem('10'), preview._SortItem('9')
        self.assertTrue(b < a)
        self.assertTrue(preview._SortItem('5') < preview._SortItem('abc'))
        self.assertFalse(preview._SortItem('abc') < preview._SortItem('5'))
        self.assertTrue(preview._SortItem('a2') < preview._SortItem('a10'))
        self.assertTrue(preview._SortItem('1,000') < preview._SortItem('2,000'))
        self.assertFalse(preview._SortItem('nan') < preview._SortItem('1'))

    def test_workbook_sheets_are_not_sortable(self):
        path = self.root / 'sheet.xlsx'
        with patch.object(preview._Loader, 'run'):
            dialog = preview.PreviewDialog(str(path))
        self.addCleanup(dialog.close)
        dialog._loaded(('sheet', [('one', 2, 1, [(0, 0, 'b'), (1, 0, 'a')])], ''))
        self.assertFalse(dialog.table.isSortingEnabled())

    # ---------------------------------------------------------------- thumbnails
    def test_media_preview_shows_a_thumbnail_when_the_shell_provides_one(self):
        path = self.root / 'clip.mp4'
        path.write_bytes(b'x')
        thumb = QImage(40, 30, QImage.Format_RGB32)
        thumb.fill(Qt.blue)
        with patch.object(preview, '_media_information', return_value=([('a', 'b')], 'n')), \
                patch.object(preview, '_shell_thumbnail', return_value=thumb):
            dialog = self.open_dialog(path)
            self.wait_for(lambda: dialog.thumbnail.isVisible())
        self.assertEqual(dialog.thumbnail.pixmap().width(), 40)
        self.assertTrue(dialog.info_panel.isVisible())

    def test_missing_thumbnail_does_not_break_the_info_view(self):
        path = self.root / 'clip.mp4'
        path.write_bytes(b'x')
        with patch.object(preview, '_media_information', return_value=([('a', 'b')], 'n')), \
                patch.object(preview, '_shell_thumbnail', side_effect=preview.PreviewError('none')):
            dialog = self.open_dialog(path)
            QTest.qWait(150)
        self.assertFalse(dialog.thumbnail.isVisible())
        self.assertTrue(dialog.info_panel.isVisible())

    def test_stale_thumbnail_is_ignored_after_switching_files(self):
        first, second = self.root / 'a.mp4', self.root / 'b.txt'
        first.write_bytes(b'x')
        second.write_text('hi')
        thumb = QImage(10, 10, QImage.Format_RGB32)
        thumb.fill(Qt.green)

        def slow(_path, size=320):
            QTest.qWait(150)
            return thumb

        with patch.object(preview, '_media_information', return_value=([('a', 'b')], 'n')), \
                patch.object(preview, '_shell_thumbnail', side_effect=slow):
            dialog = self.open_dialog(first)
            dialog.navigate_to(str(second))
            QTest.qWait(400)
        self.assertFalse(dialog.thumbnail.isVisible())

    def test_real_shell_thumbnail_either_returns_an_image_or_a_preview_error(self):
        png = self.root / 'pic.png'
        image = QImage(64, 64, QImage.Format_RGB32)
        image.fill(Qt.red)
        image.save(str(png))
        try:
            result = preview._shell_thumbnail(str(png), 64)
        except preview.PreviewError:
            return
        self.assertFalse(result.isNull())

    # ---------------------------------------------------------------- motion / accessibility
    def test_fade_in_runs_unless_animation_is_disabled(self):
        dialog = preview.PreviewDialog(str(self.make_files('f.txt')[0]))
        self.addCleanup(dialog.close)
        with patch.object(motion, 'animations_enabled', return_value=False):
            self.assertIsNone(motion.fade_in(dialog))
        self.assertEqual(dialog.windowOpacity(), 1.0)
        with patch.object(motion, 'animations_enabled', return_value=True):
            animation = motion.fade_in(dialog, 40)
            self.assertIsNotNone(animation)
            self.assertEqual(dialog.windowOpacity(), 0.0)
            self.wait_for(lambda: dialog.windowOpacity() >= 0.99, timeout=3)

    def test_environment_flag_disables_animation(self):
        motion._cache.clear()
        with patch.dict(os.environ, {'TABEX_NO_ANIMATION': '1'}):
            self.assertFalse(motion.animations_enabled())
        motion._cache.clear()

    def test_controls_have_accessible_names(self):
        dialog = self.open_dialog(self.make_files('acc.txt')[0])
        for widget in (dialog.text, dialog.table, dialog.markdown, dialog.word, dialog.info_panel, dialog.search,
                       dialog.status, dialog.nav_previous, dialog.nav_next, dialog.open_default, dialog.reveal,
                       dialog.copy_path, dialog.type_badge):
            with self.subTest(widget=widget.objectName() or type(widget).__name__):
                self.assertTrue(widget.accessibleName())
        self.assertEqual(dialog.nav_previous.focusPolicy(), Qt.TabFocus)


if __name__ == '__main__':
    unittest.main()
