import os
import importlib.util
from pathlib import Path
import sys
import tempfile
import time
import types
import unittest
from unittest.mock import Mock, patch
import zipfile

from PyQt5.QtCore import QFileInfo, Qt, QUrl
from PyQt5.QtGui import QImage, QTextDocument
from PyQt5.QtTest import QTest
from PyQt5.QtWidgets import QApplication, QFileIconProvider, QPushButton

from tabexplorer import preview
from tabexplorer import firmware_preview as firmware
from tabexplorer.mainwindow import MainWindow


def _has_modules(*names):
    return all(importlib.util.find_spec(name) is not None for name in names)


class PreviewTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)

    def wait_for(self, condition):
        deadline = time.monotonic() + 5
        while not condition() and time.monotonic() < deadline:
            QTest.qWait(10)
        self.assertTrue(condition())

    def test_text_encodings_binary_and_truncated_character(self):
        path = self.root / 'text.txt'
        path.write_bytes('中文 hello'.encode('gb18030'))
        self.assertIn('中文', preview.load_preview(str(path))[1])
        path.write_bytes(b'\xff\xfe' + 'hello 中文'.encode('utf-16-le'))
        self.assertIn('中文', preview.load_preview(str(path))[1])
        path.write_bytes(b'a' * 8 + '中'.encode('utf-8'))
        with patch.object(preview, 'TEXT_LIMIT', 10):
            _, text, notice = preview.load_preview(str(path))
        self.assertEqual(text, 'a' * 8)
        self.assertTrue(notice)
        path.write_bytes(b'MZ\x00binary')
        self.assertEqual(preview.load_preview(str(path))[0], 'hex')

    def test_txt_legacy_encodings_and_odd_content_are_previewable(self):
        path = self.root / 'legacy.txt'
        samples = (
            ('latin-1 accents', 'caf\u00e9 \u00a9 2024'.encode('cp1252')),
            ('invalid gb18030 byte', 'ok '.encode() + b'\xa9' + b' more'),
            ('utf-16 without BOM', 'hello \u4e2d\u6587 world'.encode('utf-16-le')),
            ('utf-16 BE without BOM', 'hello world'.encode('utf-16-be')),
            ('utf-32 BOM', 'hello'.encode('utf-32')),
            ('big5', '\u7e41\u9ad4\u4e2d\u6587\u6587\u4ef6'.encode('big5')),
            ('shift-jis', '\u65e5\u672c\u8a9e\u306e\u30c6\u30ad\u30b9\u30c8'.encode('shift_jis')),
            ('stray NUL', b'line one\n' * 200 + b'x\x00y\n'),
            ('ANSI escapes', b'\x1b[31mred\x1b[0m\nplain'),
            ('mixed UTF-8 and GBK', 'utf8 \u4e2d\u6587\n'.encode() + 'gbk \u4e2d\u6587'.encode('gb18030')),
        )
        for label, data in samples:
            with self.subTest(label):
                path.write_bytes(data)
                kind, text, _notice = preview.load_preview(str(path))
                self.assertEqual(kind, 'text')
                self.assertTrue(text.strip())
        path.write_bytes('hello \u4e2d\u6587'.encode('utf-16-le'))
        self.assertEqual(preview.load_preview(str(path))[1], 'hello \u4e2d\u6587')
        path.write_bytes(b'')
        self.assertEqual(preview.load_preview(str(path))[:2], ('text', ''))
        path.write_bytes(bytes(range(256)) * 8)
        self.assertEqual(preview.load_preview(str(path))[0], 'hex')

    def test_large_log_shows_its_end_and_gz_text_is_readable(self):
        import gzip
        path = self.root / 'big.log'
        path.write_text('\n'.join(f'line {i}' for i in range(100)), encoding='utf-8')
        with patch.object(preview, 'TEXT_LIMIT', 200):
            kind, text, notice = preview.load_preview(str(path))
        self.assertEqual(kind, 'text')
        self.assertTrue(text.endswith('line 99'))
        self.assertNotIn('line 0\n', text)
        self.assertIn(preview.tr("\u4ec5\u663e\u793a\u6587\u4ef6\u672b\u5c3e\u90e8\u5206\u3002"), notice)
        archive = self.root / 'notes.txt.gz'
        with gzip.open(archive, 'wb') as stream:
            stream.write('compressed hello'.encode())
        self.assertEqual(preview.load_preview(str(archive))[:2], ('text', 'compressed hello'))

    def test_csv_and_tsv_open_as_table_and_search(self):
        path = self.root / 'data.csv'
        path.write_text('name,city\n"Smith, J",Paris\nLi,"Bei\nJing"\n', encoding='utf-8')
        kind, sheets, _notice = preview.load_preview(str(path))
        self.assertEqual(kind, 'sheet')
        _name, rows, columns, cells = sheets[0]
        self.assertEqual((rows, columns), (3, 2))
        self.assertIn((1, 0, 'Smith, J'), cells)
        tsv = self.root / 'data.tsv'
        tsv.write_text('a\tb\n1\t2\n', encoding='utf-8')
        self.assertIn((1, 1, '2'), preview.load_preview(str(tsv))[1][0][3])
        semi = self.root / 'semi.csv'
        semi.write_text('a;b\n1;2\n', encoding='utf-8')
        self.assertIn((1, 1, '2'), preview.load_preview(str(semi))[1][0][3])
        dialog = preview.PreviewDialog(str(path))
        self.addCleanup(dialog.close)
        dialog.show()
        self.wait_for(lambda: dialog._kind == 'sheet')
        self.assertTrue(dialog.table.isVisible())
        self.assertFalse(dialog.sheets.isVisible())
        dialog.search.setText('Paris')
        dialog.find_next()
        self.assertEqual((dialog.table.currentRow(), dialog.table.currentColumn()), (1, 1))

    def test_extra_text_formats_odf_rtf_sqlite_and_svg(self):
        odt = self.root / 'doc.odt'
        with zipfile.ZipFile(odt, 'w') as stream:
            stream.writestr(
                'content.xml',
                '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
                'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:text>'
                '<text:h>Title</text:h><text:p>Hello <text:s/>world</text:p></office:text></office:body>'
                '</office:document-content>')
        kind, text, _notice = preview.load_preview(str(odt))
        self.assertEqual(kind, 'text')
        self.assertIn('Title', text)
        self.assertIn('Hello  world', text)
        rtf = self.root / 'doc.rtf'
        rtf.write_bytes(rb"{\rtf1\ansi\ansicpg1252{\fonttbl{\f0 Arial;}}\f0 Hello \b bold\b0  caf\'e9 \u20013?\par Next}")
        text = preview.load_preview(str(rtf))[1]
        self.assertIn('Hello bold caf\u00e9', text)
        self.assertIn('\u4e2d', text)
        self.assertNotIn('Arial', text)
        self.assertIn('Next', text)
        import sqlite3
        database = self.root / 'data.db'
        connection = sqlite3.connect(database)
        connection.execute('CREATE TABLE people (id INTEGER, name TEXT)')
        connection.execute("INSERT INTO people VALUES (1, 'A')")
        connection.commit()
        connection.close()
        kind, text, _notice = preview.load_preview(str(database))
        self.assertEqual(kind, 'text')
        self.assertIn('[TABLE] people', text)
        self.assertIn('CREATE TABLE people', text)
        fake = self.root / 'fake.db'
        fake.write_bytes(b'\x00\x01\x02not sqlite')
        self.assertEqual(preview.load_preview(str(fake))[0], 'info')
        svg = self.root / 'broken.svg'
        svg.write_text('<svg xmlns="http://www.w3.org/2000/svg"><rect width="1" height="1"/></svg>', encoding='utf-8')
        self.assertIn(preview.load_preview(str(svg))[0], ('image', 'text', 'code'))

    def test_image_and_archive_listing(self):
        image = QImage(3, 2, QImage.Format_RGB32)
        image.fill(Qt.red)
        path = self.root / 'image.png'
        self.assertTrue(image.save(str(path)))
        kind, result, _ = preview.load_preview(str(path))
        self.assertEqual((kind, result.width(), result.height()), ('image', 3, 2))
        archive = self.root / 'data.zip'
        with zipfile.ZipFile(archive, 'w') as stream:
            stream.writestr('folder/example.txt', 'not extracted')
        self.assertIn('folder/example.txt', preview.load_preview(str(archive))[1])
        self.assertFalse((self.root / 'folder').exists())

    def test_optional_document_preview_can_be_disabled_without_disabling_basic_preview(self):
        text = self.root / 'note.txt'
        text.write_text('basic preview remains', encoding='utf-8')
        pdf = self.root / 'document.pdf'
        pdf.write_bytes(b'%PDF')
        with patch.object(preview, '_ADVANCED_DOCUMENT_PREVIEW_ENABLED', False):
            self.assertEqual(preview.load_preview(str(text))[1], 'basic preview remains')
            with self.assertRaises(preview.PreviewError):
                preview.load_preview(str(pdf))

    def test_image_fits_viewport_and_double_click_restores_original_pixels(self):
        for width, height in ((1920, 1080), (4096, 512)):
            with self.subTest(size=(width, height)):
                image = QImage(width, height, QImage.Format_RGB32)
                image.fill(Qt.red)
                path = self.root / 'diagram.png'
                self.assertTrue(image.save(str(path)))
                dialog = preview.PreviewDialog(str(path))
                self.addCleanup(dialog.close)
                dialog.resize(900, 650)
                dialog.show()
                self.wait_for(lambda: dialog._kind == 'image')
                def fits():
                    size = dialog.image_scroll.viewport().size()
                    return dialog.image.width() <= size.width() and dialog.image.height() <= size.height()
                self.wait_for(fits)
                self.assertAlmostEqual(dialog.image.width() / dialog.image.height(), width / height, delta=0.1)
                QTest.mouseDClick(dialog.image, Qt.LeftButton)
                self.wait_for(lambda: dialog.image.width() == width)
                self.assertEqual(dialog.image.height(), height)
                self.assertGreater(dialog.image_scroll.horizontalScrollBar().maximum(), 0)
                dialog.image_zoom.click()
                dialog.resize(640, 420)
                self.wait_for(fits)
                dialog.close()

    def test_exe_preview_shows_metadata_without_reading_or_running_content(self):
        path = self.root / 'sample.EXE'
        path.write_bytes(b'This is not executable content to display')
        with patch('builtins.open', side_effect=AssertionError('unexpected content read')), \
                patch('tabexplorer.preview.debug_print'):
            kind, fields, notice = preview.load_preview(str(path))
        self.assertEqual(kind, 'exe')
        values = dict(fields)
        self.assertEqual(values[preview.tr("文件名")], 'sample.EXE')
        self.assertEqual(values[preview.tr("文件路径")], str(path))
        self.assertEqual(values[preview.tr("大小")], f'{path.stat().st_size} B')
        self.assertIn(preview.tr("该文件没有可用的版本信息。"), notice)

        dialog = preview.PreviewDialog(str(path))
        dialog.show()
        self.addCleanup(dialog.close)
        for _ in range(200):
            self.app.processEvents()
            if dialog._kind:
                break
            QTest.qWait(10)
        self.assertEqual(dialog._kind, 'exe')
        self.assertFalse(dialog.info_panel.isHidden())
        self.assertFalse(dialog.search.isEnabled())
        self.assertIsNotNone(dialog.info_icon.pixmap())
        self.assertEqual(dialog.text.toPlainText(), '')

    def test_exe_preview_uses_version_resources_and_reports_errors(self):
        import pywintypes
        import win32api
        kind, fields, _ = preview.load_preview(sys.executable)
        language, codepage = win32api.GetFileVersionInfo(sys.executable, '\\VarFileInfo\\Translation')[0]
        version = win32api.GetFileVersionInfo(
            sys.executable, f'\\StringFileInfo\\{language:04x}{codepage:04x}\\FileVersion')
        self.assertEqual(kind, 'exe')
        self.assertEqual(dict(fields)[preview.tr("文件版本")], version)

        with patch('win32api.GetFileVersionInfo', side_effect=pywintypes.error(5, 'GetFileVersionInfo', 'denied')):
            _, fields, notice = preview.load_preview(sys.executable)
        self.assertTrue(fields)
        self.assertIn('denied', notice)

    @unittest.skipUnless(_has_modules('docx', 'mammoth'), 'optional Office preview dependencies are not installed')
    def test_office_text(self):
        from docx import Document
        image = QImage(3, 2, QImage.Format_RGB32)
        image.fill(Qt.red)
        image_path = self.root / 'embedded.png'
        self.assertTrue(image.save(str(image_path)))
        docx = self.root / 'example.docx'
        document = Document()
        document.add_heading('Hello document', level=1)
        document.add_paragraph().add_run('bold text').bold = True
        document.add_picture(str(image_path))
        document.save(docx)
        kind, (html, images), notice = preview.load_preview(str(docx))
        self.assertEqual(kind, 'word')
        self.assertIn('<h1>Hello document</h1>', html)
        self.assertIn('<strong>bold text</strong>', html)
        self.assertEqual(len(images), 1)
        self.assertFalse(next(iter(images.values())).isNull())
        self.assertTrue(notice)
        dialog = preview.PreviewDialog(str(docx))
        dialog.show()
        self.addCleanup(dialog.close)
        for _ in range(200):
            self.app.processEvents()
            if dialog._kind:
                break
            QTest.qWait(10)
        self.assertEqual(dialog._kind, 'word')
        self.assertFalse(dialog.word.document().resource(
            QTextDocument.ImageResource, QUrl(next(iter(images)))).isNull())
        self.assertTrue(dialog.word.loadResource(
            QTextDocument.ImageResource, QUrl('https://example.invalid/a.png')).isNull())
        dialog.search.setText('bold text')
        dialog.find_next()
        self.assertEqual(dialog.word.textCursor().selectedText(), 'bold text')
        pptx = self.root / 'example.pptx'
        with zipfile.ZipFile(pptx, 'w') as stream:
            stream.writestr('ppt/slides/slide1.xml',
                            '<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                            '<a:r><a:t>Hello slide</a:t></a:r></a:p>')
        self.assertIn('Hello slide', preview.load_preview(str(pptx))[1])

    @unittest.skipUnless(_has_modules('openpyxl', 'xlrd'),
                         'optional spreadsheet preview dependencies are not installed')
    def test_excel_real_workbooks_are_read_as_sheets(self):
        from openpyxl import Workbook
        book = Workbook()
        book.active.title = 'First'
        book.active['B2'] = 'Hello cell'
        book.create_sheet('Second')['A1'] = '=1+2'
        xlsx = self.root / 'example.xlsx'
        book.save(xlsx)
        kind, sheets, _ = preview.load_preview(str(xlsx))
        self.assertEqual(kind, 'sheet')
        self.assertEqual([sheet[0] for sheet in sheets], ['First', 'Second'])
        self.assertIn((1, 1, 'Hello cell'), sheets[0][3])
        self.assertIn((0, 0, '=1+2'), sheets[1][3])

        if not _has_modules('xlwt'):
            return
        import xlwt
        old = xlwt.Workbook()
        old.add_sheet('Legacy').write(0, 0, 'old Excel')
        xls = self.root / 'old.xls'
        old.save(str(xls))
        self.assertIn((0, 0, 'old Excel'), preview.load_preview(str(xls))[1][0][3])

    @unittest.skipUnless(_has_modules('pypdf', 'pypdfium2'),
                         'optional PDF preview dependencies are not installed')
    def test_pdf_renders_page_and_rejects_encrypted_file(self):
        from pypdf import PdfWriter
        from pypdf.generic import DecodedStreamObject, NameObject
        writer = PdfWriter()
        page = writer.add_blank_page(width=100, height=100)
        stream = DecodedStreamObject()
        stream.set_data(b'1 0 0 rg 10 10 50 50 re f')
        page[NameObject('/Contents')] = writer._add_object(stream)
        writer.add_blank_page(width=100, height=100)
        pdf = self.root / 'example.pdf'
        with pdf.open('wb') as stream:
            writer.write(stream)
        kind, (image, count, scale, sizes), _ = preview.load_preview(str(pdf))
        self.assertEqual((kind, count), ('pdf', 2))
        self.assertEqual(sizes, [(100.0, 100.0), (100.0, 100.0)])
        self.assertAlmostEqual(scale, 1.5)
        self.assertGreater(image.pixelColor(30, 90).red(), 200)
        self.assertLess(image.pixelColor(30, 90).green(), 50)
        second, _, _ = preview._render_pdf_page(str(pdf), 1, 1.0)
        self.assertGreater(second.pixelColor(30, 60).green(), 200)
        writer.encrypt('password')
        with pdf.open('wb') as stream:
            writer.write(stream)
        with self.assertRaisesRegex(preview.PreviewError, 'PDF'):
            preview.load_preview(str(pdf))

    def test_space_guard_and_launch_use_isolated_preview_process(self):
        path = str(self.root / 'test.txt')
        pane = types.SimpleNamespace(_get_selected_paths=lambda: [path])
        resident = types.SimpleNamespace(open=lambda *args: False, stop=lambda: None)
        host = types.SimpleNamespace(config={'language': 'en', 'theme': 'monokai_black'}, get_active_pane=lambda: pane,
                                     _last_typing_key_at=time.monotonic(), _ensure_preview_host=lambda: resident)
        with patch('tabexplorer.mainwindow.file_view_has_focus', return_value=True), \
                patch('tabexplorer.mainwindow.subprocess.Popen') as launch:
            MainWindow._preview_selection(host)
            launch.assert_not_called()
            host._last_typing_key_at = 0
            MainWindow._preview_selection(host)
            command = launch.call_args.args[0]
            self.assertEqual(command[-5:], ['--preview', path, 'en', 'monokai_black', '0'])
            launch.reset_mock()
            opened = []
            resident.open = lambda *args: opened.append(args) or True
            MainWindow._preview_selection(host)
            launch.assert_not_called()
            self.assertEqual(opened, [(path, 'en', 'monokai_black', False)])
        with patch('tabexplorer.mainwindow.file_view_has_focus', return_value=False), \
                patch('tabexplorer.mainwindow.subprocess.Popen') as launch:
            MainWindow._preview_selection(host)
            launch.assert_not_called()

    def test_dialog_search_and_space_inside_search(self):
        path = self.root / 'text.txt'
        path.write_text('first hello world\nsecond hello world', encoding='utf-8')
        dialog = preview.PreviewDialog(str(path))
        dialog.show()
        self.addCleanup(dialog.close)
        for _ in range(100):
            self.app.processEvents()
            if dialog.text.toPlainText():
                break
            QTest.qWait(10)
        self.assertIn('second hello world', dialog.text.toPlainText())
        dialog._loaded(('text', dialog.text.toPlainText(), 'truncated'))
        dialog.search.setFocus()
        QTest.keyClicks(dialog.search, 'hello world')
        self.assertEqual(dialog.search.text(), 'hello world')
        self.assertTrue(dialog.isVisible())
        dialog.find_next()
        self.assertEqual(dialog.text.textCursor().selectedText(), 'hello world')
        self.assertEqual(dialog.status.text(), 'truncated')
        QTest.keyClick(dialog.search, Qt.Key_Escape)
        self.assertFalse(dialog.isVisible())

    def test_text_search_starts_at_first_match_and_wraps_in_both_directions(self):
        path = self.root / 'text.txt'
        path.write_text('one two one two one', encoding='utf-8')
        with patch.object(preview._Loader, 'run'):
            dialog = preview.PreviewDialog(str(path))
        self.addCleanup(dialog.close)
        dialog._loaded(('text', 'one two one two one', ''))
        cursor = dialog.text.textCursor()
        cursor.setPosition(5)
        dialog.text.setTextCursor(cursor)
        dialog.search.setText('one')
        for expected in (0, 8, 16, 0):
            dialog.find_next()
            self.assertEqual(dialog.text.textCursor().selectionStart(), expected)
        dialog.find_next(backward=True)
        self.assertEqual(dialog.text.textCursor().selectionStart(), 16)
        dialog.search.setText('two')
        dialog.find_next()
        self.assertEqual(dialog.text.textCursor().selectionStart(), 4)
        dialog.search.setText('missing')
        dialog.find_next()
        self.assertIn(preview.tr("未找到匹配内容。"), dialog.status.text())
        dialog.search.setText('one')
        dialog.find_next()
        self.assertEqual(dialog.text.textCursor().selectionStart(), 0)

    def test_enter_searches_once_and_buttons_keep_their_direction(self):
        with patch.object(preview._Loader, 'run'):
            dialog = preview.PreviewDialog(str(self.root / 'text.txt'))
        self.addCleanup(dialog.close)
        dialog._loaded(('text', 'match one\nmatch two\nmatch three', ''))
        dialog.show()
        dialog.search.setFocus()
        self.app.processEvents()
        QTest.keyClicks(dialog.search, 'match')
        for expected in (0, 10, 20, 0):
            QTest.keyClick(dialog.search, Qt.Key_Return)
            self.assertEqual(dialog.text.textCursor().selectionStart(), expected)
        buttons = {button.text(): button for button in dialog.findChildren(QPushButton)}
        QTest.mouseClick(buttons[preview.tr("上一个")], Qt.LeftButton)
        self.assertEqual(dialog.text.textCursor().selectionStart(), 20)
        QTest.mouseClick(buttons[preview.tr("下一个")], Qt.LeftButton)
        self.assertEqual(dialog.text.textCursor().selectionStart(), 0)
        dialog.search.setFocus()
        QTest.keyClick(dialog.search, Qt.Key_Enter)
        self.assertEqual(dialog.text.textCursor().selectionStart(), 10)

    def test_enter_searches_once_in_sheet_and_pdf_previews(self):
        with patch.object(preview._Loader, 'run'), patch.object(preview._Loader, 'run_pdf_text'):
            sheet = preview.PreviewDialog(str(self.root / 'sheet.xlsx'))
            self.addCleanup(sheet.close)
            sheet._loaded(('sheet', [('sheet', 2, 1, [(0, 0, 'match'), (1, 0, 'match')])], ''))
            sheet.show()
            sheet.search.setFocus()
            sheet.search.setText('match')
            self.app.processEvents()
            QTest.keyClick(sheet.search, Qt.Key_Return)
            self.assertEqual(sheet.table.currentRow(), 0)
            QTest.keyClick(sheet.search, Qt.Key_Return)
            self.assertEqual(sheet.table.currentRow(), 1)

            pdf = preview.PreviewDialog(str(self.root / 'document.pdf'))
            self.addCleanup(pdf.close)
            pdf._loaded(('pdf', (QImage(2, 2, QImage.Format_RGB32), 1, 1.0), ''))
            pdf.show()
            pdf.search.setFocus()
            pdf.search.setText('match')
            self.app.processEvents()
            QTest.keyClick(pdf.search, Qt.Key_Return)
            pdf._pdf_text_ready(('text', 'match one\nmatch two', ''))
            self.assertEqual(pdf.text.textCursor().selectionStart(), 0)
            QTest.keyClick(pdf.search, Qt.Key_Return)
            self.assertEqual(pdf.text.textCursor().selectionStart(), 10)

    def test_sheet_search_starts_at_first_match_and_resets_on_sheet_change(self):
        path = self.root / 'sheet.xlsx'
        with patch.object(preview._Loader, 'run'):
            dialog = preview.PreviewDialog(str(path))
        self.addCleanup(dialog.close)
        sheets = [('one', 2, 2, [(0, 0, 'match'), (1, 1, 'match')]),
                  ('two', 2, 2, [(0, 0, 'match'), (1, 1, 'match')])]
        dialog._loaded(('sheet', sheets, ''))
        dialog.table.setCurrentCell(0, 0)
        dialog.search.setText('match')
        for expected in ((0, 0), (1, 1), (0, 0)):
            dialog.find_next()
            self.assertEqual((dialog.table.currentRow(), dialog.table.currentColumn()), expected)
        dialog.find_next(backward=True)
        self.assertEqual((dialog.table.currentRow(), dialog.table.currentColumn()), (1, 1))
        dialog.sheets.setCurrentIndex(1)
        dialog.find_next()
        self.assertEqual((dialog.table.currentRow(), dialog.table.currentColumn()), (0, 0))

    def test_rich_text_search_starts_at_first_match(self):
        for kind, content, target_name in (
                ('markdown', 'one two one', 'markdown'),
                ('word', ('<p>one two one</p>', {}), 'word')):
            with self.subTest(kind=kind), patch.object(preview._Loader, 'run'):
                dialog = preview.PreviewDialog(str(self.root / 'document'))
                self.addCleanup(dialog.close)
                dialog._loaded((kind, content, ''))
                target = getattr(dialog, target_name)
                cursor = target.textCursor()
                cursor.setPosition(5)
                target.setTextCursor(cursor)
                dialog.search.setText('one')
                for expected in (0, 8, 0):
                    dialog.find_next()
                    self.assertEqual(target.textCursor().selectionStart(), expected)

    def test_pdf_search_respects_direction_and_searches_cached_text_immediately(self):
        with patch.object(preview._Loader, 'run'), patch.object(preview._Loader, 'run_pdf_text'):
            dialog = preview.PreviewDialog(str(self.root / 'document.pdf'))
            self.addCleanup(dialog.close)
            image = QImage(2, 2, QImage.Format_RGB32)
            dialog._loaded(('pdf', (image, 1, 1.0), ''))
            dialog.search.setText('one')
            dialog.find_next(backward=True)
            dialog._pdf_text_ready(('text', 'one two one', ''))
            self.assertEqual(dialog.text.textCursor().selectionStart(), 8)
            dialog._toggle_pdf_text()
            dialog.find_next()
            self.assertEqual(dialog.text.textCursor().selectionStart(), 0)

    def test_preview_window_stays_above_other_windows(self):
        path = self.root / 'window.txt'
        with patch.object(preview._Loader, 'run'):
            dialog = preview.PreviewDialog(str(path))
        self.addCleanup(dialog.close)
        dialog.show()
        self.assertTrue(dialog.windowFlags() & Qt.WindowStaysOnTopHint)
        dialog.showMinimized()
        self.assertTrue(dialog.isMinimized())
        dialog.showMaximized()
        self.assertTrue(dialog.isMaximized())
        self.assertTrue(dialog.windowFlags() & Qt.WindowStaysOnTopHint)

    def test_window_title_and_icon_match_file_or_folder(self):
        path = self.root / 'example.txt'
        path.write_text('preview', encoding='utf-8')
        folder = self.root / 'example folder'
        folder.mkdir()
        provider = QFileIconProvider()
        for selected in (str(path), str(folder) + os.sep):
            with self.subTest(path=selected):
                dialog = preview.PreviewDialog(selected)
                self.addCleanup(dialog.close)
                self.assertEqual(dialog.windowTitle(), os.path.basename(os.path.normpath(selected)))
                expected = provider.icon(QFileInfo(selected))
                self.assertFalse(expected.isNull())
                self.assertEqual(dialog.windowIcon().pixmap(32, 32).toImage(),
                                 expected.pixmap(32, 32).toImage())
                for _ in range(100):
                    self.app.processEvents()
                    if dialog._kind:
                        break
                    QTest.qWait(10)
                self.assertTrue(dialog._kind)

    def test_preview_window_has_working_minimize_and_maximize_buttons(self):
        import ctypes

        path = self.root / 'window.txt'
        path.write_text('preview', encoding='utf-8')
        dialog = preview.PreviewDialog(str(path))
        dialog.show()
        self.addCleanup(dialog.close)
        QTest.qWait(20)
        if os.name == 'nt':
            get_window_long = ctypes.windll.user32.GetWindowLongW
            get_window_long.argtypes = [ctypes.c_void_p, ctypes.c_int]
            get_window_long.restype = ctypes.c_long
            style = get_window_long(int(dialog.winId()), -16)
            self.assertTrue(style & 0x00020000)
            self.assertTrue(style & 0x00010000)
        dialog.showMaximized()
        QTest.qWait(20)
        self.assertTrue(dialog.isMaximized())
        dialog.showMinimized()
        QTest.qWait(20)
        self.assertTrue(dialog.isMinimized())
        dialog.showNormal()
        QTest.qWait(20)
        self.assertFalse(dialog.isMinimized())
        self.assertFalse(dialog.isMaximized())
        self.assertTrue(dialog.isVisible())

    def test_code_highlighting_handles_preprocessor_multiline_and_unicode(self):
        from tabexplorer.syntax_preview import highlight_spans
        text = '#define SIZE 4\n/* comment\ncontinued */\nconst char *s = "😀"; int value = 2;\n'
        spans = highlight_spans('example.c', text)
        self.assertTrue(any(category == 'preprocessor' for _, _, category in spans[0]))
        self.assertTrue(any(category == 'comment' for _, _, category in spans[2]))
        int_start = len('const char *s = "😀"; '.encode('utf-16-le')) // 2
        self.assertTrue(any(start == int_start and category == 'keyword' for start, _, category in spans[3]))
        self.assertTrue(highlight_spans('example.py', 'def hello():\n    return 3\n'))

    def test_code_preview_shows_line_numbers_and_current_theme(self):
        from tabexplorer import theme
        previous = theme.current_theme_id()
        theme.set_theme('monokai_black')
        self.addCleanup(theme.set_theme, previous)
        path = self.root / 'example.h'
        path.write_text('#define VALUE 1\nint function(void);\n', encoding='utf-8')
        dialog = preview.PreviewDialog(str(path))
        dialog.show()
        self.addCleanup(dialog.close)
        for _ in range(200):
            self.app.processEvents()
            if dialog._kind:
                break
            QTest.qWait(10)
        self.assertEqual(dialog._kind, 'code')
        self.assertGreater(dialog.text._numbers.width(), 0)
        self.assertIn(theme.color('editor-bg'), dialog.styleSheet())
        self.app.processEvents()
        self.assertTrue(dialog.text.document().firstBlock().layout().formats())

    @unittest.skipUnless(_has_modules('pypdf', 'pypdfium2', 'openpyxl'),
                         'optional document preview dependencies are not installed')
    def test_pdf_dialog_navigation_and_excel_dialog_search(self):
        from pypdf import PdfWriter
        writer = PdfWriter()
        writer.add_blank_page(width=100, height=800)
        writer.add_blank_page(width=100, height=800)
        pdf = self.root / 'pages.pdf'
        with pdf.open('wb') as stream:
            writer.write(stream)
        dialog = preview.PreviewDialog(str(pdf))
        dialog.show()
        self.addCleanup(dialog.close)
        for _ in range(200):
            self.app.processEvents()
            if dialog._kind == 'pdf':
                break
            QTest.qWait(10)
        self.assertEqual(dialog._kind, 'pdf')
        self.assertEqual(dialog._pdf_count, 2)
        self.assertTrue(dialog.pdf_view.isVisible())
        self.assertGreater(dialog.pdf_canvas.page_top(1), dialog.pdf_canvas.page_top(0))
        dialog.pdf_next.click()
        for _ in range(200):
            self.app.processEvents()
            if dialog.pdf_canvas.has_pixmap(1):
                break
            QTest.qWait(10)
        self.assertIn('2 / 2', dialog.pdf_page.text())
        self.assertTrue(dialog.pdf_canvas.has_pixmap(1))
        dialog.pdf_previous.click()
        self.app.processEvents()
        self.assertIn('1 / 2', dialog.pdf_page.text())
        dialog.pdf_view.verticalScrollBar().setValue(dialog.pdf_view.verticalScrollBar().maximum())
        self.app.processEvents()
        self.assertIn('2 / 2', dialog.pdf_page.text())
        dialog._change_pdf_zoom(1.25)
        self.assertIn('188%', dialog.pdf_page.text())
        dialog.close()

        from openpyxl import Workbook
        book = Workbook()
        book.active['C3'] = 'target'
        path = self.root / 'cells.xlsx'
        book.save(path)
        sheet_dialog = preview.PreviewDialog(str(path))
        sheet_dialog.show()
        self.addCleanup(sheet_dialog.close)
        for _ in range(200):
            self.app.processEvents()
            if sheet_dialog._kind == 'sheet':
                break
            QTest.qWait(10)
        self.assertEqual(sheet_dialog.table.item(2, 2).text(), 'target')
        sheet_dialog.search.setText('target')
        sheet_dialog.find_next()
        self.assertEqual((sheet_dialog.table.currentRow(), sheet_dialog.table.currentColumn()), (2, 2))

    def test_audio_and_video_are_information_only_even_when_metadata_is_missing(self):
        import builtins
        import wave
        path = self.root / 'audio.wav'
        with wave.open(str(path), 'wb') as audio:
            audio.setnchannels(1)
            audio.setsampwidth(2)
            audio.setframerate(8000)
            audio.writeframes(b'\x00\x00' * 800)
        video = self.root / 'video.MP4'
        video.write_bytes(b'no media properties')
        original = builtins.__import__

        def no_player(name, *args, **kwargs):
            if name.startswith('PyQt5.QtMultimedia'):
                raise AssertionError('Preview must not initialize a player or decoder')
            return original(name, *args, **kwargs)

        with patch('builtins.__import__', side_effect=no_player), \
                patch('subprocess.Popen', side_effect=AssertionError('unexpected launch')), \
                patch('os.startfile', side_effect=AssertionError('unexpected launch')):
            for sample in (path, video):
                with self.subTest(extension=sample.suffix):
                    dialog = preview.PreviewDialog(str(sample))
                    dialog.show()
                    self.addCleanup(dialog.close)
                    self.wait_for(lambda: dialog._kind == 'media')
                    self.assertTrue(dialog.info_panel.isVisible())
                    self.assertFalse(dialog.search_bar.isVisible())
                    self.assertFalse(dialog.controls.isVisible())
                    with patch.object(QApplication, 'clipboard') as clipboard:
                        dialog.copy_info.click()
                        details = clipboard.return_value.setText.call_args.args[0]
                        self.assertIn(str(sample), details)
                        if sample == path:
                            self.assertIn('8000 Hz', details)
                            self.assertIn('00:00:00.100', details)
                    dialog.close()

    def test_binary_pages_jump_search_and_empty_input(self):
        path = self.root / 'image.BIN'
        path.touch()
        self.assertEqual(preview.load_preview(str(path))[1].data, b'')
        with path.open('wb') as stream:
            stream.write(bytes(range(32)))
            stream.seek(0x2020)
            stream.write(b'\x00HELLO\xff')
        dialog = preview.PreviewDialog(str(path))
        self.addCleanup(dialog.close)
        dialog.show()
        self.wait_for(lambda: dialog._kind == 'hex')
        self.assertEqual(len(dialog._hex_page.data), 4096)
        self.assertNotIn('HELLO', dialog.text.toPlainText())
        self.assertFalse(dialog.hex_previous.isEnabled())
        dialog.hex_offset.setText('0x2021')
        QTest.keyClick(dialog.hex_offset, Qt.Key_Return)
        self.wait_for(lambda: dialog._hex_page.start == 0x2000)
        self.assertIn('00002020  00 48 45 4C 4C 4F FF', dialog.text.textCursor().selectedText())
        self.assertFalse(dialog.hex_next.isEnabled())
        self.assertEqual(dialog.hex_page_label.text(), '3 / 3')
        dialog.search.setText('HELLO')
        dialog.find_next()
        self.assertEqual(dialog.text.textCursor().selectedText(), 'HELLO')
        dialog.hex_offset.setText('0x3000')
        QTest.keyClick(dialog.hex_offset, Qt.Key_Return)
        self.assertEqual(dialog.status.text(), preview.tr("偏移超出文件范围。"))
        dialog.hex_previous.click()
        self.wait_for(lambda: dialog._hex_page.start == 4096)
        dialog.hex_next.click()
        self.wait_for(lambda: dialog._hex_page.start == 8192)

    def test_srecords_decode_address_widths_and_keep_good_rows_after_errors(self):
        path = self.root / 'example.S19'
        path.write_bytes(b'S1051000414267\nS1051000414200\nS2ZZ\nS1081000FF\n'
                         b'S205123456AAB4\nS30612345678AA3B\nS9031000EC\n')
        kind, rows, notice = preview.load_preview(str(path))
        self.assertEqual(kind, 'records')
        self.assertEqual(rows[0], ('1', 'S1', '0x00001000', '2', '41 42', 'OK'))
        self.assertEqual([r[-1] for r in rows[1:4]], [preview.tr("校验和不符"), preview.tr("十六进制字符无效"),
                                                        preview.tr("记录长度不符")])
        self.assertEqual(rows[4][2], '0x00123456')
        self.assertEqual(rows[5][2], '0x12345678')
        self.assertIn(preview.tr("预览范围：{} 条记录 · {} 个数据字节 · {} 条错误").format(7, 4, 3), notice)
        with patch.object(firmware, 'RECORD_BYTE_LIMIT', 21):
            _, limited, notice = preview.load_preview(str(path))
        self.assertEqual(limited, rows[:1])
        self.assertIn(preview.tr("内容已截断。"), notice)

    def test_ihex_extended_addresses_and_searchable_records(self):
        path = self.root / 'example.ihx'
        path.write_bytes(b':020000040001F9\n:02001000AABB89\n:02000004000200\n:02001000AABB89\n:00000001FF')
        dialog = preview.PreviewDialog(str(path))
        self.addCleanup(dialog.close)
        dialog.show()
        self.wait_for(lambda: dialog._kind == 'records')
        self.assertTrue(dialog.table.isVisible())
        self.assertEqual(dialog.table.item(1, 2).text(), '0x00010010')
        self.assertEqual(dialog.table.item(3, 2).text(), '?')
        dialog.search.setText('AA BB')
        for row in (1, 3, 1):
            dialog.find_next()
            self.assertEqual(dialog.table.currentRow(), row)
        dialog.errors_only.click()
        self.assertFalse(dialog.table.isRowHidden(2))
        self.assertTrue(dialog.table.isRowHidden(1))
        dialog.find_next()
        self.assertIn(preview.tr("未找到匹配内容。"), dialog.status.text())
        dialog.errors_only.click()
        dialog.find_next()
        self.assertEqual(dialog.table.currentRow(), 1)

    def test_unknown_binary_falls_back_to_file_information_but_unknown_text_is_readable(self):
        path = self.root / 'sample.unknown'
        path.write_bytes(b'\x00\x01other')
        kind, fields, notice = preview.load_preview(str(path))
        self.assertEqual(kind, 'info')
        self.assertEqual(dict(fields)[preview.tr("文件路径")], str(path))
        self.assertTrue(notice)
        path.write_text('plain text', encoding='utf-8')
        self.assertEqual(preview.load_preview(str(path))[:2], ('text', 'plain text'))

    def test_markdown_is_rendered_and_external_images_are_blocked(self):
        image = QImage(3, 2, QImage.Format_RGB32)
        image.fill(Qt.red)
        self.assertTrue(image.save(str(self.root / 'local.png')))
        path = self.root / 'readme.md'
        path.write_text('# Heading\n\n![local](local.png)\n\n**Important** text', encoding='utf-8')
        dialog = preview.PreviewDialog(str(path))
        dialog.show()
        self.addCleanup(dialog.close)
        for _ in range(200):
            self.app.processEvents()
            if dialog._kind:
                break
            QTest.qWait(10)
        self.assertEqual(dialog._kind, 'markdown')
        self.assertIn('font-weight:600', dialog.markdown.toHtml())
        local = dialog.markdown.loadResource(QTextDocument.ImageResource, QUrl('local.png'))
        self.assertFalse(local.isNull())
        remote = dialog.markdown.loadResource(QTextDocument.ImageResource, QUrl('https://example.invalid/a.png'))
        self.assertTrue(remote.isNull())
        outside = dialog.markdown.loadResource(QTextDocument.ImageResource, QUrl('../outside.png'))
        self.assertTrue(outside.isNull())
        dialog.search.setText('Important')
        dialog.find_next()
        self.assertEqual(dialog.markdown.textCursor().selectedText(), 'Important')
