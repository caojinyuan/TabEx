"""Read-only, process-isolated file preview."""

import bisect
import ctypes
import ctypes.wintypes
import codecs
import csv
import functools
import gzip
import io
import math
import os
import re
import subprocess
import sys
import tarfile
import threading
import uuid
import zipfile
from datetime import datetime
from xml.etree import ElementTree

from PyQt5.QtCore import (
    QByteArray, QBuffer, QEvent, QFileInfo, QIODevice, QObject, QRect, QSize, Qt, QTimer, QUrl, pyqtSignal,
)
from PyQt5.QtGui import (
    QColor, QFontDatabase, QImage, QImageReader, QKeySequence, QPainter, QPixmap, QTextCursor, QTextDocument,
)
from PyQt5.QtWidgets import (
    QAbstractButton, QAbstractItemView, QAbstractScrollArea, QAbstractSpinBox, QApplication, QComboBox, QDialog, QFileIconProvider, QFormLayout, QHBoxLayout, QLabel, QLineEdit,
    QHeaderView, QPlainTextEdit, QPushButton, QScrollArea, QShortcut, QSizePolicy, QTableWidget, QTableWidgetItem, QTextBrowser,
    QVBoxLayout, QWidget,
)

from .debuglog import debug_print
from . import theme
from .i18n import _set_app_language, tr
from .firmware_preview import (
    BINARY_EXTENSIONS, HEX_PAGE_BYTES, IHEX_EXTENSIONS, SREC_EXTENSIONS, read_hex_page, read_records,
)
from .motion import fade_in
from .screenshot_icons import make_icon
from .syntax_preview import CodeHighlighter, HIGHLIGHT_LIMIT, PreviewTextEdit, highlight_spans
from .system import format_file_size

TEXT_LIMIT = 5 * 1024 * 1024
DOCUMENT_LIMIT = 32 * 1024 * 1024
PDF_FILE_LIMIT = 256 * 1024 * 1024
XML_LIMIT = 8 * 1024 * 1024
ITEM_LIMIT = 1000
PAGE_LIMIT = 30
SHEET_LIMIT = 30
ROW_LIMIT = 200
COLUMN_LIMIT = 50
PDF_PIXEL_LIMIT = 12_000_000
PDF_PAGE_GAP = 12
PDF_CACHE_RADIUS = 2

TYPING_GUARD_SECONDS = 0.8
_ADVANCED_DOCUMENT_PREVIEW_ENABLED = True
IMAGE_EXTENSIONS = {
    '.bmp', '.cur', '.gif', '.icns', '.ico', '.jpeg', '.jpg', '.pbm', '.pgm', '.png',
    '.ppm', '.svg', '.svgz', '.tga', '.tif', '.tiff', '.wbmp', '.webp', '.xbm', '.xpm',
}
VIDEO_EXTENSIONS = {'.mp4', '.m4v', '.mov', '.avi', '.mkv', '.wmv', '.mpg', '.mpeg', '.webm', '.mts', '.m2ts',
                    '.3gp', '.flv', '.vob', '.ogv'}
AUDIO_EXTENSIONS = {'.mp3', '.wav', '.flac', '.ogg', '.m4a', '.aac', '.wma', '.opus', '.aif', '.aiff', '.mka',
                    '.mid', '.midi', '.ac3', '.ape', '.amr'}
PE_EXTENSIONS = {'.exe', '.dll', '.sys', '.ocx', '.cpl', '.scr'}
INFO_EXTENSIONS = {'.elf', '.axf', '.msi', '.msix', '.iso', '.dmp', '.lnk', '.com'}
CODE_EXTENSIONS = {
    '.c', '.h', '.cc', '.cpp', '.cxx', '.hpp', '.hxx', '.py', '.js', '.ts', '.java',
    '.cs', '.go', '.rs', '.xml', '.json', '.yaml', '.yml', '.html', '.css', '.sh', '.ps1',
    '.svg', '.bat', '.cmd', '.sql', '.php', '.rb', '.lua', '.kt', '.swift', '.vue', '.jsx', '.tsx',
    '.scss', '.less', '.toml', '.ini', '.cfg', '.cmake', '.mk', '.s', '.asm', '.proto', '.gradle',
    '.ipynb', '.jsonl', '.arxml', '.xsd', '.xaml',
}
TEXT_EXTENSIONS = {
    '.txt', '.log', '.csv', '.tsv', '.conf', '.properties', '.env', '.rst', '.tex', '.srt', '.vtt', '.nfo',
    '.diff', '.patch', '.reg', '.inf', '.map', '.ld', '.lds', '.dbc', '.a2l', '.ldf', '.pem', '.crt', '.cer',
}
CSV_EXTENSIONS = {'.csv', '.tsv'}
CSV_ROW_LIMIT = 1000
ZIP_EXTENSIONS = {'.zip', '.jar', '.apk', '.whl', '.epub', '.war', '.ear', '.aar', '.vsix', '.nupkg', '.xpi', '.crx'}
ODF_EXTENSIONS = {'.odt', '.ods', '.odp'}
SQLITE_EXTENSIONS = {'.db', '.sqlite', '.sqlite3', '.db3'}
TAIL_EXTENSIONS = {'.log'}
NO_HIGHLIGHT_EXTENSIONS = ({'.docx', '.pptx', '.rtf', '.tar', '.tgz', '.gz', '.bz2', '.xz'}
                           | ZIP_EXTENSIONS | ODF_EXTENSIONS | SQLITE_EXTENSIONS)
DEGRADED_EXTENSIONS = {'.docx', '.pptx', '.xls', '.xlsx', '.xlsm', '.xltx', '.xltm', '.xlsb',
                       '.odt', '.ods', '.odp', '.rtf'}
UNSAFE_OPEN_EXTENSIONS = (PE_EXTENSIONS | INFO_EXTENSIONS | {
    '.bat', '.cmd', '.ps1', '.psm1', '.vbs', '.vbe', '.js', '.jse', '.wsf', '.wsh', '.hta', '.reg', '.jar',
    '.msi', '.msp', '.scr', '.pif', '.lnk', '.url', '.application', '.gadget', '.cpl', '.msc', '.appx',
    '.py', '.pyw', '.sh'})
SIBLING_LIMIT = 5000
THUMBNAIL_SIZE = 320
NAVIGATION_KINDS = ('image', 'media', 'exe', 'info')


class PreviewError(Exception):
    pass


def is_typing_key(vk, ctrl, alt):
    return not (ctrl or alt) and (0x30 <= vk <= 0x5A or 0xBA <= vk <= 0xC0 or 0xDB <= vk <= 0xDF)


class _GUITHREADINFO(ctypes.Structure):
    _fields_ = [
        ('cbSize', ctypes.wintypes.DWORD), ('flags', ctypes.wintypes.DWORD),
        ('hwndActive', ctypes.wintypes.HWND), ('hwndFocus', ctypes.wintypes.HWND),
        ('hwndCapture', ctypes.wintypes.HWND), ('hwndMenuOwner', ctypes.wintypes.HWND),
        ('hwndMoveSize', ctypes.wintypes.HWND), ('hwndCaret', ctypes.wintypes.HWND),
        ('rcCaret', ctypes.wintypes.RECT),
    ]


def file_view_has_focus():
    try:
        user32 = ctypes.windll.user32
        user32.GetForegroundWindow.restype = ctypes.wintypes.HWND
        user32.GetWindowThreadProcessId.argtypes = [ctypes.wintypes.HWND, ctypes.POINTER(ctypes.wintypes.DWORD)]
        user32.GetWindowThreadProcessId.restype = ctypes.wintypes.DWORD
        user32.GetGUIThreadInfo.argtypes = [ctypes.wintypes.DWORD, ctypes.POINTER(_GUITHREADINFO)]
        user32.GetClassNameW.argtypes = [ctypes.wintypes.HWND, ctypes.wintypes.LPWSTR, ctypes.c_int]
        foreground = user32.GetForegroundWindow()
        if not foreground:
            return False
        thread = user32.GetWindowThreadProcessId(foreground, None)
        info = _GUITHREADINFO()
        info.cbSize = ctypes.sizeof(info)
        if not user32.GetGUIThreadInfo(thread, ctypes.byref(info)) or not info.hwndFocus:
            return False
        name = ctypes.create_unicode_buffer(128)
        user32.GetClassNameW(info.hwndFocus, name, len(name))
        return name.value.lower() in ('directuihwnd', 'syslistview32', 'shelldll_defview')
    except (OSError, AttributeError) as error:
        debug_print(f"[Preview] focus lookup failed: {error}")
        return False


def _read_xml(archive, name):
    info = archive.getinfo(name)
    if info.file_size > XML_LIMIT:
        raise PreviewError(tr("文档内容过大，无法预览。"))
    return ElementTree.fromstring(archive.read(info))


def _office_text(path, ext):
    with zipfile.ZipFile(path) as archive:
        names = archive.namelist()
        if ext == '.pptx':
            slides = sorted((name for name in names if re.fullmatch(r'ppt/slides/slide\d+\.xml', name)),
                            key=lambda name: int(re.search(r'\d+', name).group()))
            result = []
            for name in slides[:PAGE_LIMIT]:
                root = _read_xml(archive, name)
                texts = [node.text for node in root.iter(
                    '{http://schemas.openxmlformats.org/drawingml/2006/main}t') if node.text]
                result.append(f'--- {name} ---\n' + '\n'.join(texts))
                if sum(len(item) for item in result) >= TEXT_LIMIT:
                    result.append(tr("内容已截断。"))
                    break
            if len(slides) > PAGE_LIMIT:
                result.append(tr("内容已截断。"))
            return '\n\n'.join(result)
    raise PreviewError(tr("此文件格式不支持预览。"))


def _word_document(path):
    import mammoth

    with zipfile.ZipFile(path) as archive:
        infos = archive.infolist()
        if sum(item.file_size for item in infos) > 128 * 1024 * 1024 or any(
                item.file_size > 32 * 1024 * 1024 for item in infos if item.filename.endswith('.xml')):
            raise PreviewError(tr("文档内容过大，无法预览。"))

    images = {}
    image_bytes = 0

    def convert_image(image):
        nonlocal image_bytes
        if len(images) >= 50:
            return {}
        with image.open() as stream:
            data = stream.read(10 * 1024 * 1024 + 1)
        image_bytes += len(data)
        if len(data) > 10 * 1024 * 1024 or image_bytes > 20 * 1024 * 1024:
            return {}
        buffer = QBuffer()
        buffer.setData(QByteArray(data))
        buffer.open(QIODevice.ReadOnly)
        reader = QImageReader(buffer)
        size = reader.size()
        if not size.isValid() or size.width() * size.height() > 20_000_000:
            return {}
        if max(size.width(), size.height()) > 2000:
            size.scale(QSize(2000, 2000), Qt.KeepAspectRatio)
            reader.setScaledSize(size)
        decoded = reader.read()
        if decoded.isNull():
            return {}
        url = f'tabex-preview-image:{len(images)}'
        images[url] = decoded
        return {'src': url}

    with open(path, 'rb') as stream:
        result = mammoth.convert_to_html(stream, convert_image=mammoth.images.img_element(convert_image),
                                         external_file_access=False, include_embedded_style_map=False)
    if len(result.value) > TEXT_LIMIT:
        raise PreviewError(tr("文档内容过大，无法预览。"))
    return result.value, images


def _spreadsheet(path, ext):
    if os.path.getsize(path) > DOCUMENT_LIMIT:
        raise PreviewError(tr("文档内容过大，无法预览。"))
    sheets, total = [], 0
    if ext == '.xls':
        import xlrd
        book = xlrd.open_workbook(path, on_demand=True)
        try:
            for name in book.sheet_names()[:SHEET_LIMIT]:
                sheet = book.sheet_by_name(name)
                cells = []
                for row in range(min(sheet.nrows, ROW_LIMIT)):
                    for column in range(min(sheet.ncols, COLUMN_LIMIT)):
                        cell = sheet.cell(row, column)
                        if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                            continue
                        value = cell.value
                        if cell.ctype == xlrd.XL_CELL_DATE:
                            value = xlrd.xldate.xldate_as_datetime(value, book.datemode)
                        elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                            value = bool(value)
                        elif cell.ctype == xlrd.XL_CELL_ERROR:
                            value = xlrd.error_text_from_code.get(value, str(value))
                        text = str(value)[:10000]
                        total += len(text)
                        if total > TEXT_LIMIT:
                            raise PreviewError(tr("电子表格内容过大，无法预览。"))
                        cells.append((row, column, text))
                sheets.append((name, min(sheet.nrows, ROW_LIMIT), min(sheet.ncols, COLUMN_LIMIT), cells))
                book.unload_sheet(name)
        finally:
            book.release_resources()
    else:
        from openpyxl import load_workbook
        with zipfile.ZipFile(path) as archive:
            infos = archive.infolist()
            if sum(item.file_size for item in infos) > 128 * 1024 * 1024 or any(
                    item.file_size > 32 * 1024 * 1024 for item in infos if item.filename.endswith('.xml')):
                raise PreviewError(tr("电子表格内容过大，无法预览。"))
        book = load_workbook(path, read_only=True, data_only=False, keep_links=False)
        try:
            cached = load_workbook(path, read_only=True, data_only=True, keep_links=False)
        except Exception:
            book.close()
            raise
        try:
            for sheet in book.worksheets[:SHEET_LIMIT]:
                rows = min(sheet.max_row or ROW_LIMIT, ROW_LIMIT)
                columns = min(sheet.max_column or COLUMN_LIMIT, COLUMN_LIMIT)
                cells = []
                source_rows = sheet.iter_rows(max_row=rows, max_col=columns, values_only=True)
                cached_rows = cached[sheet.title].iter_rows(max_row=rows, max_col=columns, values_only=True)
                for row_index, (row, cached_row) in enumerate(zip(source_rows, cached_rows)):
                    for column, (value, cached_value) in enumerate(zip(row, cached_row)):
                        if value is None:
                            continue
                        if isinstance(value, str) and value.startswith('=') and cached_value is not None:
                            value = cached_value
                        text = str(value)[:10000]
                        total += len(text)
                        if total > TEXT_LIMIT:
                            raise PreviewError(tr("电子表格内容过大，无法预览。"))
                        cells.append((row_index, column, text))
                sheets.append((sheet.title, rows, columns, cells))
        finally:
            cached.close()
            book.close()
    if not sheets:
        raise PreviewError(tr("电子表格没有可预览的工作表。"))
    return sheets


_PDFIUM_LOCK = threading.RLock()


def _open_pdf(path):
    import pypdfium2
    try:
        return pypdfium2.PdfDocument(path)
    except pypdfium2.PdfiumError as error:
        if 'password' in str(error).lower():
            raise PreviewError(tr("加密 PDF 无法预览。")) from error
        raise PreviewError(tr("无法打开 PDF：{}").format(error)) from error


def _render_pdfium_page(document, index, zoom):
    page = document[index]
    try:
        width, height = page.get_size()
        if not math.isfinite(width) or not math.isfinite(height) or width <= 0 or height <= 0:
            raise PreviewError(tr("PDF 页面尺寸无效。"))
        scale = min(zoom, math.sqrt(PDF_PIXEL_LIMIT / (width * height)))
        bitmap = page.render(scale=scale, rev_byteorder=True, draw_annots=True)
        try:
            image = QImage(bytes(bitmap.buffer), bitmap.width, bitmap.height, bitmap.stride, QImage.Format_RGB888).copy()
            if image.isNull():
                raise PreviewError(tr("无法渲染 PDF 页面。"))
            return image, scale
        finally:
            bitmap.close()
    finally:
        page.close()


def _pdf_document_sizes(document):
    sizes = []
    for index in range(len(document)):
        width, height = document.get_page_size(index)
        if not math.isfinite(width) or not math.isfinite(height) or width <= 0 or height <= 0:
            width, height = 612.0, 792.0
        sizes.append((float(width), float(height)))
    return sizes


def _load_pdf(path, index, zoom, with_sizes=False):
    with _PDFIUM_LOCK:
        document = _open_pdf(path)
        try:
            count = len(document)
            if not count:
                raise PreviewError(tr("PDF 没有可预览的页面。"))
            if not 0 <= index < count:
                raise PreviewError(tr("PDF 页码无效。"))
            image, scale = _render_pdfium_page(document, index, zoom)
            if with_sizes:
                return image, count, scale, _pdf_document_sizes(document)
            return image, count, scale
        finally:
            document.close()


def _render_pdf_page(path, index, zoom):
    return _load_pdf(path, index, zoom)


def _pdf_text(path):
    from pypdf import PdfReader
    reader = PdfReader(path)
    if reader.is_encrypted:
        raise PreviewError(tr("加密 PDF 无法预览。"))
    pages = []
    for index, page in enumerate(reader.pages):
        if index >= PAGE_LIMIT:
            break
        pages.append(f'--- {index + 1} ---\n' + (page.extract_text() or ''))
        if sum(len(item) for item in pages) >= TEXT_LIMIT:
            break
    return 'text', '\n\n'.join(pages)[:TEXT_LIMIT], tr("仅显示前 30 页提取的文本，不保留原始排版。")


_WIDE_BOMS = ((codecs.BOM_UTF32_LE, 'utf-32'), (codecs.BOM_UTF32_BE, 'utf-32'),
              (codecs.BOM_UTF16_LE, 'utf-16'), (codecs.BOM_UTF16_BE, 'utf-16'))
_FALLBACK_ENCODINGS = ('utf-8-sig', 'gb18030', 'big5', 'shift_jis', 'euc_kr')
_ENCODING_LABELS = {
    'utf-8-sig': 'UTF-8', 'utf-16': 'UTF-16', 'utf-16-le': 'UTF-16 LE', 'utf-16-be': 'UTF-16 BE',
    'utf-32': 'UTF-32', 'gb18030': 'GB18030', 'big5': 'Big5', 'shift_jis': 'Shift-JIS',
    'euc_kr': 'EUC-KR', 'cp1252': 'Windows-1252',
}


def _guess_wide_encoding(sample):
    pairs = len(sample) // 2
    if pairs < 4:
        return None
    even_zero, odd_zero = sample[0::2].count(0), sample[1::2].count(0)
    if odd_zero > pairs * 0.3 and even_zero < pairs * 0.05:
        return 'utf-16-le'
    if even_zero > pairs * 0.3 and odd_zero < pairs * 0.05:
        return 'utf-16-be'
    return None


def _decode_text_with_encoding(data, truncated=False):
    """Decode text without failing on legacy encodings; binary data raises PreviewError."""
    preferred = next((name for bom, name in _WIDE_BOMS if data.startswith(bom)), None)
    if preferred is None:
        sample = data[:8192]
        preferred = _guess_wide_encoding(sample)
        if preferred is None and sample.count(0) > len(sample) * 0.01:
            raise PreviewError(tr("此文件格式不支持预览。"))
    text = encoding = None
    for candidate in ((preferred,) if preferred else ()) + _FALLBACK_ENCODINGS:
        try:
            text = codecs.getincrementaldecoder(candidate)().decode(data, final=not truncated)
        except UnicodeDecodeError:
            continue
        encoding = candidate
        break
    if text is None:
        encoding = 'cp1252'
        text = codecs.getincrementaldecoder(encoding)('replace').decode(data, final=True)
    text = text.replace('\x00', '\u2400')
    sample = text[:4096]
    if sum(c < ' ' and c not in '\t\n\r\f\x1b' for c in sample) > len(sample) * 0.1:
        raise PreviewError(tr("此文件格式不支持预览。"))
    return text, _ENCODING_LABELS.get(encoding, encoding)


def _decode_text(data, truncated=False):
    return _decode_text_with_encoding(data, truncated)[0]


def _read_text_bytes(path, ext):
    """Return (data, truncated, from_end); logs larger than the limit show their end."""
    if ext == '.gz':
        with gzip.open(path, 'rb') as stream:
            data = stream.read(TEXT_LIMIT + 1)
        return data[:TEXT_LIMIT], len(data) > TEXT_LIMIT, False
    with open(path, 'rb') as stream:
        data = stream.read(TEXT_LIMIT + 1)
        if len(data) > TEXT_LIMIT and ext in TAIL_EXTENSIONS and not data.startswith(tuple(bom for bom, _ in _WIDE_BOMS)):
            size = os.fstat(stream.fileno()).st_size
            stream.seek(max(0, size - TEXT_LIMIT))
            tail = stream.read(TEXT_LIMIT)
            cut = tail.find(b'\n')
            if 0 <= cut < len(tail) - 1:
                tail = tail[cut + 1:]
            return tail, True, True
    return data[:TEXT_LIMIT], len(data) > TEXT_LIMIT, False


def _csv_table(text, ext):
    first = next((line for line in text[:8192].splitlines() if line.strip()), '')
    delimiter = '\t' if ext == '.tsv' else (max(',;\t|', key=first.count) if first else ',')
    cells, rows, columns, clipped = [], 0, 0, False
    try:
        for row_index, row in enumerate(csv.reader(io.StringIO(text, newline=''), delimiter=delimiter)):
            if row_index >= CSV_ROW_LIMIT:
                clipped = True
                break
            rows = row_index + 1
            clipped = clipped or len(row) > COLUMN_LIMIT
            columns = max(columns, min(len(row), COLUMN_LIMIT))
            for column, value in enumerate(row[:COLUMN_LIMIT]):
                if value:
                    cells.append((row_index, column, value[:10000]))
    except csv.Error:
        return None
    if not rows:
        return None
    return ('csv', rows, max(columns, 1), cells), clipped


def _column_letter(index):
    name = ''
    while index:
        index, remainder = divmod(index - 1, 26)
        name = chr(65 + remainder) + name
    return name


def _odf_text(path):
    if os.path.getsize(path) > DOCUMENT_LIMIT:
        raise PreviewError(tr("文档内容过大，无法预览。"))
    with zipfile.ZipFile(path) as archive:
        root = _read_xml(archive, 'content.xml')
    text_ns = '{urn:oasis:names:tc:opendocument:xmlns:text:1.0}'

    def paragraph(node):
        parts = [node.text or '']
        for child in node:
            tag = child.tag.rsplit('}', 1)[-1]
            if tag == 's':
                parts.append(' ' * int(child.get(text_ns + 'c', '1') or 1))
            elif tag == 'tab':
                parts.append('\t')
            elif tag == 'line-break':
                parts.append('\n')
            else:
                parts.append(paragraph(child))
            parts.append(child.tail or '')
        return ''.join(parts)

    lines, size = [], 0

    def collect(node, out):
        tag = node.tag.rsplit('}', 1)[-1]
        if tag in ('p', 'h'):
            out.append(paragraph(node))
        elif tag == 'table-row':
            cells = []
            for cell in node:
                inner = []
                for child in cell:
                    collect(child, inner)
                cells.append(' '.join(inner))
            row = '\t'.join(cells).rstrip('\t')
            if row:
                out.append(row)
        else:
            for child in node:
                collect(child, out)

    collect(root, lines)
    result = []
    for line in lines:
        size += len(line) + 1
        result.append(line)
        if size > TEXT_LIMIT:
            break
    return '\n'.join(result), size > TEXT_LIMIT


_RTF_SKIP_WORDS = {
    'fonttbl', 'colortbl', 'stylesheet', 'info', 'pict', 'header', 'footer', 'headerl', 'headerr', 'footerl',
    'footerr', 'footnote', 'themedata', 'colorschememapping', 'datastore', 'latentstyles', 'listtable',
    'listoverridetable', 'rsidtbl', 'generator', 'fldinst', 'object', 'xmlnstbl',
}
_RTF_CHARS = {
    'emdash': '\u2014', 'endash': '\u2013', 'bullet': '\u2022', 'lquote': '\u2018', 'rquote': '\u2019',
    'ldblquote': '\u201c', 'rdblquote': '\u201d', 'tab': '\t', 'par': '\n', 'line': '\n', 'page': '\n',
}
_RTF_TOKEN = re.compile(r"\\([a-zA-Z]+)(-?\d+)? ?|\\'([0-9a-fA-F]{2})|\\([^a-zA-Z0-9])|([{}])|([^\\{}]+)")


def _rtf_text(path):
    if os.path.getsize(path) > DOCUMENT_LIMIT:
        raise PreviewError(tr("文档内容过大，无法预览。"))
    with open(path, 'rb') as stream:
        raw = stream.read()
    if not raw.lstrip().startswith(b'{\\rtf'):
        raise PreviewError(tr("此文件格式不支持预览。"))
    source = raw.decode('latin-1')
    found = re.search(r'\\ansicpg(\d+)', source[:4096])
    codepage = 'cp' + found.group(1) if found else 'cp1252'
    try:
        codecs.lookup(codepage)
    except LookupError:
        codepage = 'cp1252'
    out, pending, depth, skip_depth, group_start, fallback = [], bytearray(), 0, None, False, 0

    def flush():
        if pending:
            out.append(pending.decode(codepage, 'replace'))
            pending.clear()

    for match in _RTF_TOKEN.finditer(source):
        word, number, hexa, symbol, brace, plain = match.groups()
        if brace:
            flush()
            if brace == '{':
                depth += 1
                group_start = True
            else:
                if skip_depth == depth:
                    skip_depth = None
                depth = max(0, depth - 1)
                group_start = False
            continue
        starting, group_start = group_start, False
        if starting and skip_depth is None and (symbol == '*' or word in _RTF_SKIP_WORDS):
            skip_depth = depth
        if skip_depth is not None:
            continue
        if hexa:
            if fallback:
                fallback -= 1
            else:
                pending.append(int(hexa, 16))
        elif word:
            flush()
            if word == 'u' and number:
                out.append(chr(int(number) % 65536))
                fallback = 1
            elif word in _RTF_CHARS:
                out.append(_RTF_CHARS[word])
        elif symbol:
            flush()
            if symbol in '\\{}':
                out.append(symbol)
            elif symbol == '~':
                out.append('\u00a0')
        elif plain:
            flush()
            plain = plain.replace('\r', '').replace('\n', '')
            if fallback:
                plain, fallback = plain[fallback:], max(0, fallback - len(plain))
            out.append(plain)
    flush()
    return re.sub(r'\n{3,}', '\n\n', ''.join(out)).strip()


def _sqlite_summary(path):
    import sqlite3
    import time
    from pathlib import Path

    with open(path, 'rb') as stream:
        if stream.read(16) != b'SQLite format 3\x00':
            return None
    connection = sqlite3.connect(Path(os.path.abspath(path)).as_uri() + '?mode=ro&immutable=1', uri=True, timeout=1)
    connection.text_factory = lambda value: value.decode('utf-8', 'replace')
    deadline = time.monotonic() + 3
    connection.set_progress_handler(lambda: 1 if time.monotonic() > deadline else 0, 10000)
    try:
        entries = connection.execute(
            "SELECT type, name, sql FROM sqlite_master WHERE name NOT LIKE 'sqlite_%' "
            "ORDER BY CASE type WHEN 'table' THEN 0 WHEN 'view' THEN 1 ELSE 2 END, name LIMIT ?",
            (ITEM_LIMIT,)).fetchall()
        lines = [tr("SQLite 数据库：{} 个对象").format(len(entries)), '']
        for kind, name, sql in entries:
            title = f'[{kind.upper()}] {name}'
            if kind == 'table':
                try:
                    count = connection.execute('SELECT COUNT(*) FROM "' + name.replace('"', '""') + '"').fetchone()[0]
                    title += '  (' + tr("{} 行").format(count) + ')'
                except sqlite3.Error as error:
                    debug_print(f"[Preview] SQLite row count unavailable: {error}")
            lines += [title, (sql or '').strip(), '']
        return '\n'.join(lines).rstrip()
    finally:
        connection.close()


def _file_fields(path):
    details = os.stat(path)
    return [
        (tr("文件名"), os.path.basename(path)),
        (tr("类型"), os.path.splitext(path)[1].lstrip('.').upper() or tr("文件")),
        (tr("文件路径"), os.path.abspath(path)),
        (tr("大小"), format_file_size(details.st_size)),
        (tr("修改时间"), datetime.fromtimestamp(details.st_mtime).strftime('%Y-%m-%d %H:%M:%S')),
    ]


def _exe_information(path):
    import pywintypes
    import win32api

    fields = _file_fields(path)
    notice = tr("仅显示文件信息，不会执行程序。")
    try:
        translations = win32api.GetFileVersionInfo(path, '\\VarFileInfo\\Translation') or ()
        found = set()
        names = (
            ('FileDescription', tr("文件说明")),
            ('CompanyName', tr("公司名称")),
            ('FileVersion', tr("文件版本")),
            ('ProductVersion', tr("产品版本")),
        )
        for language, codepage in translations:
            for name, label in names:
                if name in found:
                    continue
                subblock = f'\\StringFileInfo\\{language:04x}{codepage:04x}\\{name}'
                value = win32api.GetFileVersionInfo(path, subblock)
                if value:
                    fields.append((label, str(value)[:1024]))
                    found.add(name)
        if not found:
            notice += ' ' + tr("该文件没有可用的版本信息。")
    except pywintypes.error as error:
        debug_print(f"[Preview] executable version information unavailable: {error}")
        if error.winerror in (1812, 1813, 1814, 1815):
            notice += ' ' + tr("该文件没有可用的版本信息。")
        else:
            notice += ' ' + tr("无法读取版本信息：{}").format(error.strerror)
    return fields, notice


def _media_information(path):
    import pythoncom
    from win32com.propsys import propsys, pscon

    fields = _file_fields(path)
    notice = tr("仅显示媒体信息，不会播放文件。")
    store = None
    initialized = False
    extra = []
    try:
        pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        initialized = True
        store = propsys.SHGetPropertyStoreFromParsingName(os.path.abspath(path))

        def number(key):
            try:
                value = store.GetValue(key).GetValue()
            except pythoncom.com_error as error:
                debug_print(f"[Preview] media property unavailable: {error}")
                return 0
            return value if isinstance(value, int) and value > 0 else 0

        duration = number(pscon.PKEY_Media_Duration)
        if duration:
            ms = duration // 10_000
            extra.append((tr("时长"), f'{ms // 3_600_000:02}:{ms // 60_000 % 60:02}:{ms // 1000 % 60:02}.{ms % 1000:03}'))
        if os.path.splitext(path)[1].lower() in VIDEO_EXTENSIONS:
            width, height = number(pscon.PKEY_Video_FrameWidth), number(pscon.PKEY_Video_FrameHeight)
            if width and height:
                extra.append((tr("分辨率"), f'{width} × {height}'))
            rate = number(pscon.PKEY_Video_FrameRate)
            if rate:
                extra.append((tr("帧率"), f'{rate / 1000:g} fps'))
        for label, key, unit in ((tr("采样率"), pscon.PKEY_Audio_SampleRate, ' Hz'),
                                 (tr("声道数"), pscon.PKEY_Audio_ChannelCount, ''),
                                 (tr("音频码率"), pscon.PKEY_Audio_EncodingBitrate, ' bit/s')):
            value = number(key)
            if value:
                extra.append((label, f'{value}{unit}'))
    except pythoncom.com_error as error:
        debug_print(f"[Preview] media properties unavailable: {error}")
    finally:
        store = None
        if initialized:
            pythoncom.CoUninitialize()
    if not extra:
        notice += ' ' + tr("系统未提供更多媒体属性。")
    return fields + extra, notice


def _read_image(path, original=False):
    reader = QImageReader(path)
    reader.setAutoTransform(True)
    size = reader.size()
    if size.isValid() and size.width() * size.height() > 80_000_000:
        raise PreviewError(tr("图片过大，无法预览。"))
    if not original and size.isValid() and max(size.width(), size.height()) > 3000:
        size.scale(QSize(3000, 3000), Qt.KeepAspectRatio)
        reader.setScaledSize(size)
    image = reader.read()
    if image.isNull():
        raise PreviewError(tr("无法读取图片：{}").format(reader.errorString()))
    return image


def load_preview(path):
    """Return (kind, content, notice); never execute or modify the selected file."""
    if os.path.isdir(path):
        names = []
        with os.scandir(path) as entries:
            for entry in entries:
                names.append(entry.name + ('/' if entry.is_dir(follow_symlinks=False) else ''))
                if len(names) >= ITEM_LIMIT + 1:
                    break
        notice = tr("内容已截断。") if len(names) > ITEM_LIMIT else (tr("文件夹为空。") if not names else '')
        return 'text', '\n'.join(names[:ITEM_LIMIT]), notice
    ext = os.path.splitext(path)[1].lower()
    if (ext in {'.pdf', '.docx', '.pptx', '.xls', '.xlsx', '.xlsm', '.xltx', '.xltm', '.xlsb'}
            and not _ADVANCED_DOCUMENT_PREVIEW_ENABLED):
        raise PreviewError(tr("请在“设置 → 工具集成”中启用 PDF / Office 文档预览。"))
    if ext in PE_EXTENSIONS:
        fields, notice = _exe_information(path)
        return 'exe', fields, notice
    if ext in VIDEO_EXTENSIONS | AUDIO_EXTENSIONS:
        fields, notice = _media_information(path)
        return 'media', fields, notice
    if ext in INFO_EXTENSIONS:
        return 'info', _file_fields(path), tr("仅显示文件信息，不会执行程序。")
    if ext in BINARY_EXTENSIONS:
        return 'hex', read_hex_page(path), ''
    if ext in SREC_EXTENSIONS | IHEX_EXTENSIONS:
        rows, notice = read_records(path, ext in SREC_EXTENSIONS)
        return 'records', rows, notice
    if ext in IMAGE_EXTENSIONS:
        try:
            return 'image', _read_image(path), ''
        except PreviewError:
            if ext != '.svg':
                raise
    if ext in ('.xls', '.xlsx', '.xlsm', '.xltx', '.xltm'):
        return 'sheet', _spreadsheet(path, ext), tr("只显示单元格内容；样式、图表和图片可能不同。")
    if ext == '.xlsb':
        raise PreviewError(tr("不支持 XLSB（二进制工作簿）预览；请用默认程序打开，或另存为 XLSX。"))
    if ext in ('.docx', '.pptx'):
        if os.path.getsize(path) > DOCUMENT_LIMIT:
            raise PreviewError(tr("文档内容过大，无法预览。"))
        if ext == '.docx':
            return 'word', _word_document(path), tr("简化排版预览：表格线、页眉页脚、文本框和部分样式可能与原文档不同。")
        content = _office_text(path, ext)
        notice = tr("仅提取幻灯片文字，不显示版式、图片和动画。")
        if len(content) > TEXT_LIMIT:
            notice += ' ' + tr("内容已截断。")
        return 'text', content[:TEXT_LIMIT], notice
    if ext == '.pdf':
        if os.path.getsize(path) > PDF_FILE_LIMIT:
            raise PreviewError(tr("文档内容过大，无法预览。"))
        return 'pdf', _load_pdf(path, 0, 1.5, with_sizes=True), ''
    if ext in ZIP_EXTENSIONS:
        with zipfile.ZipFile(path) as archive:
            entries = archive.infolist()
            return 'text', '\n'.join(item.filename for item in entries[:ITEM_LIMIT]), \
                tr("内容已截断。") if len(entries) > ITEM_LIMIT else ''
    if ext in ('.tar', '.tgz', '.gz', '.bz2', '.xz') and tarfile.is_tarfile(path):
        names = []
        with tarfile.open(path, 'r:*') as archive:
            for item in archive:
                names.append(item.name)
                if len(names) > ITEM_LIMIT:
                    break
        return 'text', '\n'.join(names[:ITEM_LIMIT]), tr("内容已截断。") if len(names) > ITEM_LIMIT else ''
    if ext in ODF_EXTENSIONS:
        content, clipped = _odf_text(path)
        notice = tr("仅显示提取的文本，不保留原始排版。")
        return 'text', content, notice + (' ' + tr("内容已截断。") if clipped else '')
    if ext == '.rtf':
        content = _rtf_text(path)
        notice = tr("仅显示提取的文本，不保留原始排版。")
        return 'text', content[:TEXT_LIMIT], notice + (' ' + tr("内容已截断。") if len(content) > TEXT_LIMIT else '')
    if ext in SQLITE_EXTENSIONS:
        summary = _sqlite_summary(path)
        if summary is not None:
            return 'text', summary, tr("仅显示数据库结构和行数；不会修改数据库。")
    data, truncated, from_end = _read_text_bytes(path, ext)
    text_ext = os.path.splitext(path[:-3])[1].lower() if ext == '.gz' else ext
    kind = 'markdown' if text_ext in ('.md', '.markdown') else 'text'
    try:
        text, encoding = _decode_text_with_encoding(data, truncated and not from_end)
    except (PreviewError, UnicodeDecodeError):
        if ext != '.gz' and (kind == 'markdown' or ext in CODE_EXTENSIONS or ext in TEXT_EXTENSIONS):
            return 'hex', read_hex_page(path), ''
        return 'info', _file_fields(path), tr("没有适用的内容预览，仅显示文件信息。")
    notes = [tr("编码：{}").format(encoding)] if encoding != 'UTF-8' else []
    if not text and not truncated:
        notes.append(tr("文件为空。"))
    if from_end:
        notes.append(tr("仅显示文件末尾部分。"))
    elif truncated:
        notes.append(tr("内容已截断。"))
    if text_ext in CSV_EXTENSIONS and ext != '.gz':
        table = _csv_table(text, ext)
        if table:
            sheet, clipped = table
            if clipped:
                notes.append(tr("表格视图仅显示前 {} 行、{} 列。").format(CSV_ROW_LIMIT, COLUMN_LIMIT))
            return 'sheet', [sheet], ' '.join(notes)
    return kind, text, ' '.join(notes)


def _natural_key(text):
    """自然排序键：按奇偶位置区分文本与数字，保证列表逐项类型一致、可比较。"""
    return [int(part) if index % 2 else part.casefold() for index, part in enumerate(re.split(r'(\d+)', text))]


def _natural_compare(left, right):
    try:
        return ctypes.windll.shlwapi.StrCmpLogicalW(left, right)
    except (OSError, AttributeError):
        a, b = _natural_key(left), _natural_key(right)
        return (a > b) - (a < b)


def list_siblings(path):
    """同目录下的文件（按资源管理器的自然排序，跳过隐藏/系统文件）；当前文件始终包含在内。"""
    absolute = os.path.abspath(path)
    directory = os.path.dirname(absolute)
    entries = []
    with os.scandir(directory) as scan:
        for entry in scan:
            try:
                if entry.is_dir(follow_symlinks=False):
                    continue
                attributes = getattr(entry.stat(follow_symlinks=False), 'st_file_attributes', 0)
            except OSError:
                continue
            if attributes & 0x6 and os.path.normcase(entry.path) != os.path.normcase(absolute):
                continue
            entries.append(entry.path)
            if len(entries) >= SIBLING_LIMIT:
                break
    if not any(os.path.normcase(item) == os.path.normcase(absolute) for item in entries):
        entries.append(absolute)
    entries.sort(key=functools.cmp_to_key(
        lambda a, b: _natural_compare(os.path.basename(a), os.path.basename(b))))
    return entries


def can_open_default(path):
    """仅允许对非可执行类型的普通文件使用“用默认程序打开”，避免预览窗口成为运行程序的入口。"""
    return os.path.isfile(path) and os.path.splitext(path)[1].lower() not in UNSAFE_OPEN_EXTENSIONS


class _GUID(ctypes.Structure):
    _fields_ = [('Data1', ctypes.wintypes.DWORD), ('Data2', ctypes.wintypes.WORD),
                ('Data3', ctypes.wintypes.WORD), ('Data4', ctypes.c_ubyte * 8)]


class _BITMAP(ctypes.Structure):
    _fields_ = [('bmType', ctypes.wintypes.LONG), ('bmWidth', ctypes.wintypes.LONG),
                ('bmHeight', ctypes.wintypes.LONG), ('bmWidthBytes', ctypes.wintypes.LONG),
                ('bmPlanes', ctypes.wintypes.WORD), ('bmBitsPixel', ctypes.wintypes.WORD),
                ('bmBits', ctypes.c_void_p)]


class _BITMAPINFOHEADER(ctypes.Structure):
    _fields_ = [('biSize', ctypes.wintypes.DWORD), ('biWidth', ctypes.wintypes.LONG),
                ('biHeight', ctypes.wintypes.LONG), ('biPlanes', ctypes.wintypes.WORD),
                ('biBitCount', ctypes.wintypes.WORD), ('biCompression', ctypes.wintypes.DWORD),
                ('biSizeImage', ctypes.wintypes.DWORD), ('biXPelsPerMeter', ctypes.wintypes.LONG),
                ('biYPelsPerMeter', ctypes.wintypes.LONG), ('biClrUsed', ctypes.wintypes.DWORD),
                ('biClrImportant', ctypes.wintypes.DWORD)]


_IID_SHELL_ITEM_IMAGE_FACTORY = '{bcc18b79-ba16-442f-80c4-8a59c30c463b}'


def _hbitmap_to_image(hbitmap):
    gdi32, user32 = ctypes.windll.gdi32, ctypes.windll.user32
    gdi32.GetObjectW.argtypes = (ctypes.wintypes.HGDIOBJ, ctypes.c_int, ctypes.c_void_p)
    gdi32.GetDIBits.argtypes = (ctypes.wintypes.HDC, ctypes.wintypes.HBITMAP, ctypes.wintypes.UINT,
                                ctypes.wintypes.UINT, ctypes.c_void_p, ctypes.c_void_p, ctypes.wintypes.UINT)
    user32.GetDC.restype = ctypes.wintypes.HDC
    user32.GetDC.argtypes = (ctypes.wintypes.HWND,)
    user32.ReleaseDC.argtypes = (ctypes.wintypes.HWND, ctypes.wintypes.HDC)
    bitmap = _BITMAP()
    if not gdi32.GetObjectW(hbitmap, ctypes.sizeof(bitmap), ctypes.byref(bitmap)):
        raise PreviewError('bitmap')
    width, height = bitmap.bmWidth, abs(bitmap.bmHeight)
    if not (0 < width <= 4096 and 0 < height <= 4096):
        raise PreviewError('bitmap size')
    header = _BITMAPINFOHEADER(ctypes.sizeof(_BITMAPINFOHEADER), width, -height, 1, 32, 0, 0, 0, 0, 0, 0)
    buffer = ctypes.create_string_buffer(width * height * 4)
    dc = user32.GetDC(None)
    try:
        copied = gdi32.GetDIBits(dc, hbitmap, 0, height, buffer, ctypes.byref(header), 0)
    finally:
        user32.ReleaseDC(None, dc)
    if copied != height:
        raise PreviewError('bitmap bits')
    data = bytes(buffer)
    fmt = QImage.Format_ARGB32_Premultiplied if any(data[3::4]) else QImage.Format_RGB32
    return QImage(data, width, height, width * 4, fmt).copy()


def _shell_thumbnail(path, size=THUMBNAIL_SIZE):
    """由系统外壳生成的缩略图（视频首帧、音频封面等）；不播放、不执行文件。失败抛出 PreviewError。"""
    if os.name != 'nt':
        raise PreviewError('unsupported')
    ole32, shell32, gdi32 = ctypes.windll.ole32, ctypes.windll.shell32, ctypes.windll.gdi32
    shell32.SHCreateItemFromParsingName.argtypes = (ctypes.wintypes.LPCWSTR, ctypes.c_void_p,
                                                    ctypes.POINTER(_GUID), ctypes.POINTER(ctypes.c_void_p))
    shell32.SHCreateItemFromParsingName.restype = ctypes.c_long
    gdi32.DeleteObject.argtypes = (ctypes.wintypes.HGDIOBJ,)
    initialized = ole32.CoInitializeEx(None, 2) in (0, 1)
    factory = ctypes.c_void_p()
    try:
        iid = _GUID.from_buffer_copy(uuid.UUID(_IID_SHELL_ITEM_IMAGE_FACTORY).bytes_le)
        if shell32.SHCreateItemFromParsingName(os.path.abspath(path), None, ctypes.byref(iid),
                                               ctypes.byref(factory)) != 0 or not factory:
            raise PreviewError('no thumbnail provider')
        table = ctypes.cast(factory, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p)))[0]
        get_image = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.wintypes.SIZE, ctypes.c_int,
                                       ctypes.POINTER(ctypes.wintypes.HBITMAP))(table[3])
        release = ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)(table[2])
        hbitmap = ctypes.wintypes.HBITMAP()
        try:
            result = get_image(factory, ctypes.wintypes.SIZE(size, size), 0x8, ctypes.byref(hbitmap))  # THUMBNAILONLY
            if result != 0 or not hbitmap:
                raise PreviewError('no thumbnail')
            try:
                return _hbitmap_to_image(hbitmap)
            finally:
                gdi32.DeleteObject(hbitmap)
        finally:
            release(factory)
    finally:
        if initialized:
            ole32.CoUninitialize()


def _number_value(text):
    text = text.strip().replace(',', '').rstrip('%')
    if not text or text.lower() in ('nan', 'inf', '-inf', 'infinity', '+inf'):
        return None
    try:
        return float(text)
    except ValueError:
        return None


class _SortItem(QTableWidgetItem):
    """表格排序项：数字按数值、文本按自然顺序比较，数字排在文本之前。"""

    def __lt__(self, other):
        left, right = self.text(), other.text()
        number_left, number_right = _number_value(left), _number_value(right)
        if number_left is not None and number_right is not None:
            return number_left < number_right
        if (number_left is None) != (number_right is None):
            return number_left is not None
        return _natural_key(left) < _natural_key(right)


_inflight = set()
_inflight_lock = threading.Lock()


def _spawn(loader, method, *args):
    """在后台线程运行 loader.method；在线程结束前持有 loader 的强引用，避免切换文件或关闭窗口后
    Python 对象被回收、工作线程向已销毁的 QObject 发射信号造成崩溃。"""
    with _inflight_lock:
        _inflight.add(loader)

    def run():
        try:
            method(*args)
        finally:
            with _inflight_lock:
                _inflight.discard(loader)

    thread = threading.Thread(target=run, daemon=True)
    thread.start()
    return thread


class _SiblingLoader(QObject):
    completed = pyqtSignal(object)

    def run(self, path):
        try:
            result = list_siblings(path)
        except OSError as error:
            debug_print(f"[Preview] sibling listing failed: {error}")
            result = []
        self.completed.emit(result)


def _preview_error_text(error):
    if isinstance(error, ImportError):
        from .optional_components import component_installed
        if not component_installed('documents'):
            return tr("请先在“设置 → 工具集成”中安装 PDF / Office 预览组件。")
    return str(error) or type(error).__name__


class _MarkdownBrowser(QTextBrowser):
    def __init__(self, path, parent=None):
        super().__init__(parent)
        self.set_path(path)
        self.setOpenLinks(False)
        self.setOpenExternalLinks(False)

    def set_path(self, path):
        self._directory = os.path.realpath(os.path.dirname(os.path.abspath(path)))
        self.document().setBaseUrl(QUrl.fromLocalFile(self._directory + os.sep))

    def loadResource(self, resource_type, name):
        if resource_type != QTextDocument.ImageResource:
            return None
        url = self.document().baseUrl().resolved(name)
        if not url.isLocalFile():
            return QImage()
        path = os.path.realpath(url.toLocalFile())
        try:
            if os.path.commonpath((self._directory, path)) != self._directory or os.path.getsize(path) > 10 * 1024 * 1024:
                return QImage()
            reader = QImageReader(path)
            size = reader.size()
            if not size.isValid() or size.width() * size.height() > 20_000_000:
                return QImage()
            return reader.read()
        except (OSError, ValueError) as error:
            debug_print(f"[Preview] Markdown image unavailable: {error}")
            return QImage()


class _WordBrowser(QTextBrowser):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setOpenLinks(False)
        self.setOpenExternalLinks(False)

    def loadResource(self, resource_type, name):
        return QImage() if resource_type == QTextDocument.ImageResource else None


class _Loader(QObject):
    completed = pyqtSignal(object)
    failed = pyqtSignal(str)

    def run(self, path):
        try:
            result = load_preview(path)
            kind, content, notice = result
            if kind == 'text' and os.path.isfile(path) and os.path.splitext(path)[1].lower() not in NO_HIGHLIGHT_EXTENSIONS:
                content = content.replace('\r\n', '\n').replace('\r', '\n')
                spans = highlight_spans(path, content)
                if spans is None and len(content) > HIGHLIGHT_LIMIT and os.path.splitext(path)[1].lower() in CODE_EXTENSIONS:
                    notice = ' '.join(filter(None, (notice, tr("文件过大，已关闭语法高亮。"))))
                result = ('code', (content, spans), notice) if spans else ('text', content, notice)
        except Exception as error:
            debug_print(f"[Preview] load failed: {type(error).__name__}: {error}")
            self.failed.emit(_preview_error_text(error))
        else:
            self.completed.emit(result)

    def run_pdf_text(self, path):
        try:
            result = _pdf_text(path)
        except Exception as error:
            debug_print(f"[Preview] PDF text failed: {type(error).__name__}: {error}")
            self.failed.emit(_preview_error_text(error))
        else:
            self.completed.emit(result)


class _PageLoader(QObject):
    completed = pyqtSignal(object, object)
    failed = pyqtSignal(object, str)

    def run(self, read_page, path, request):
        try:
            result = read_page(path, *request)
        except Exception as error:
            debug_print(f"[Preview] page load failed: {type(error).__name__}: {error}")
            self.failed.emit(request, _preview_error_text(error))
        else:
            self.completed.emit(request, result)


class _PdfRenderer(QObject):
    """常驻后台线程：文档只打开一次，按 GUI 给出的优先顺序逐页渲染；新请求整体替换旧队列。"""
    rendered = pyqtSignal(int, int, float, object)
    failed = pyqtSignal(int, int, str)

    def __init__(self, path):
        super().__init__()
        self._path = path
        self._condition = threading.Condition()
        self._queue = []
        self._token = 0
        self._zoom = 1.0
        self._closed = False
        self._started = False

    def request(self, token, zoom, indexes):
        with self._condition:
            if self._closed:
                return
            self._token, self._zoom, self._queue = token, zoom, list(indexes)
            self._condition.notify()
            start = not self._started and bool(self._queue)
            self._started = self._started or start
        if start:
            _spawn(self, self._run)

    def close(self):
        with self._condition:
            self._closed = True
            self._queue = []
            self._condition.notify()

    def _run(self):
        document = None
        try:
            while True:
                with self._condition:
                    while not self._queue and not self._closed:
                        self._condition.wait()
                    if self._closed:
                        return
                    index = self._queue.pop(0)
                    token, zoom = self._token, self._zoom
                try:
                    with _PDFIUM_LOCK:
                        if document is None:
                            document = _open_pdf(self._path)
                        image, _scale = _render_pdfium_page(document, index, zoom)
                except Exception as error:
                    debug_print(f"[Preview] PDF page {index} failed: {type(error).__name__}: {error}")
                    self.failed.emit(token, index, _preview_error_text(error))
                else:
                    self.rendered.emit(token, index, zoom, image)
        finally:
            if document is not None:
                with _PDFIUM_LOCK:
                    document.close()


class _PdfPageCanvas(QWidget):
    """按页面尺寸竖向排列所有页；未渲染的页画占位，已渲染的页缩放绘制到页面矩形。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._sizes = []
        self._tops = []
        self._zoom = 1.0
        self._pixmaps = {}
        self._failed = set()

    def clear(self):
        self._sizes, self._tops, self._pixmaps, self._failed = [], [], {}, set()
        self.setFixedSize(0, 0)

    def set_document(self, sizes, zoom):
        self._sizes = list(sizes)
        self._pixmaps, self._failed = {}, set()
        self.set_zoom(zoom)

    def set_zoom(self, zoom):
        self._zoom = zoom
        tops, y, width = [], PDF_PAGE_GAP, 0
        for page_width, page_height in self._sizes:
            tops.append(y)
            y += max(1, round(page_height * zoom)) + PDF_PAGE_GAP
            width = max(width, max(1, round(page_width * zoom)))
        self._tops = tops
        self.setFixedSize(width + 2 * PDF_PAGE_GAP, y)
        self.update()

    def page_count(self):
        return len(self._sizes)

    def page_top(self, index):
        return self._tops[index]

    def page_height(self, index):
        return max(1, round(self._sizes[index][1] * self._zoom))

    def page_rect(self, index):
        page_width, page_height = self._sizes[index]
        width, height = max(1, round(page_width * self._zoom)), max(1, round(page_height * self._zoom))
        return QRect((self.width() - width) // 2, self._tops[index], width, height)

    def page_at(self, y):
        if not self._tops:
            return 0
        return max(0, bisect.bisect_right(self._tops, y) - 1)

    def visible_pages(self, top, bottom):
        if not self._tops:
            return []
        first = self.page_at(top)
        if self._tops[first] + self.page_height(first) < top:
            first = min(first + 1, len(self._tops) - 1)
        last = self.page_at(bottom)
        return list(range(first, max(first, last) + 1))

    def set_pixmap(self, index, pixmap, zoom):
        if 0 <= index < len(self._sizes):
            self._pixmaps[index] = (pixmap, zoom)
            self._failed.discard(index)
            self.update(self.page_rect(index))

    def mark_failed(self, index):
        if 0 <= index < len(self._sizes):
            self._failed.add(index)
            self.update(self.page_rect(index))

    def needs(self, index, zoom):
        if index in self._failed:
            return False
        cached = self._pixmaps.get(index)
        return cached is None or not math.isclose(cached[1], zoom, rel_tol=1e-3)

    def keep_only(self, indexes):
        keep = set(indexes)
        for index in [index for index in self._pixmaps if index not in keep]:
            del self._pixmaps[index]

    def has_pixmap(self, index):
        return index in self._pixmaps

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.SmoothPixmapTransform)
        area = event.rect()
        border = QColor(theme.color('chrome-border') or '#c8c8c8')
        muted = QColor(theme.color('fg-muted') or '#808080')
        for index in self.visible_pages(area.top(), area.bottom()):
            rect = self.page_rect(index)
            cached = self._pixmaps.get(index)
            if cached is not None:
                painter.drawPixmap(rect, cached[0])
            else:
                painter.fillRect(rect, QColor('#ffffff'))
                painter.setPen(muted)
                label = tr("无法渲染 PDF 页面。") if index in self._failed else str(index + 1)
                painter.drawText(rect, Qt.AlignCenter, label)
            painter.setPen(border)
            painter.drawRect(rect.adjusted(0, 0, -1, -1))
        painter.end()


class PreviewDialog(QDialog):
    def __init__(self, path):
        super().__init__()
        self.setWindowFlags(
            Qt.Dialog | Qt.WindowTitleHint | Qt.WindowCloseButtonHint |
            Qt.WindowMinimizeButtonHint | Qt.WindowMaximizeButtonHint | Qt.WindowSystemMenuHint |
            Qt.WindowStaysOnTopHint
        )
        self._path = path
        self._kind = ''
        self._pdf_index, self._pdf_zoom, self._pdf_count = 0, 1.5, 0
        self._pdf_renderer = None
        self._pdf_token = 0
        self._pdf_text_loaded = False
        self._pdf_text_mode = False
        self._pdf_search_backward = False
        self._search_fresh = True
        self._sheets = []
        self._sheet_notice = None
        self._generation = 0
        self._siblings, self._sibling_index = [], -1
        self._thumb_loader = None
        self._details = ''
        self._highlighter = None
        self._image_fitted = True
        self._image_full_size = False
        filename_text = os.path.basename(os.path.normpath(path)) or path
        self.setWindowTitle(filename_text)
        file_info = QFileInfo(path)
        icon = QFileIconProvider().icon(file_info)
        if icon.isNull():
            debug_print(f"[Preview] file icon unavailable: {path}")
        self.setWindowIcon(icon)
        self.resize(900, 650)
        theme.bind_style(self, """
            QDialog { background: @dialog-bg; color: @fg; }
            QPlainTextEdit, QTextBrowser, QTableWidget, QScrollArea { background: @editor-bg; color: @fg;
                border: 1px solid @chrome-border; border-radius: 12px; selection-background-color: @selection-bg;
                selection-color: @selection-fg; }
            QLineEdit, QComboBox { background: @input-bg; color: @input-fg;
                border: 1px solid @input-border; border-radius: 8px; padding: 5px 10px; }
            QLineEdit:focus, QComboBox:focus { border: 1.5px solid @focus-border; }
            QPushButton { background: @palette-button; color: @fg; border: 1px solid @chrome-border;
                border-radius: 8px; padding: 5px 12px; }
            QPushButton:hover:!disabled { background: @toolbar-hover-bg; border-color: @input-border; }
            QPushButton:checked { border-color: @focus-border; background: @selection-bg; color: @selection-fg; }
            QLabel { color: @fg; }
            QLabel#previewType { background: @surface-card; color: @fg-muted; border: 1px solid @chrome-border;
                border-radius: 10px; padding: 2px 10px; font-weight: 600; }
            QLabel#previewStatus { color: @fg-muted; }
            QLabel#previewStateTitle { font-size: 13pt; font-weight: 600; }
            QLabel#previewStateMessage { color: @fg-muted; }
            QPushButton#previewIcon { padding: 4px; min-width: 22px; max-width: 30px; }
        """)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(10)
        heading = QHBoxLayout()
        heading.setSpacing(6)
        self.nav_previous = self._icon_button('chevron_left', tr("上一个文件 (Alt+←)"))
        self.nav_next = self._icon_button('chevron_right', tr("下一个文件 (Alt+→)"))
        self.nav_label = QLabel(self)
        self.nav_label.setObjectName('previewStatus')
        self.nav_previous.clicked.connect(lambda: self._navigate(-1))
        self.nav_next.clicked.connect(lambda: self._navigate(1))
        for widget in (self.nav_previous, self.nav_next, self.nav_label):
            heading.addWidget(widget)
            widget.hide()
        self.filename_label = QLabel(filename_text, self)
        filename = self.filename_label
        filename.setTextFormat(Qt.PlainText)
        filename.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        filename.setToolTip(path)
        title_font = filename.font()
        title_font.setBold(True)
        title_font.setPointSize(max(11, title_font.pointSize()))
        filename.setFont(title_font)
        heading.addWidget(filename, 1)
        file_type = tr("文件夹") if file_info.isDir() else os.path.splitext(path)[1].upper().lstrip('.') or tr("文件")
        self.type_badge = QLabel(self)
        badge = self.type_badge
        badge.setTextFormat(Qt.PlainText)
        badge.setText(file_type[:16])
        badge.setObjectName('previewType')
        heading.addWidget(badge)
        self.open_default = self._icon_button('open_external', tr("用默认程序打开"))
        self.open_default.clicked.connect(self._open_default)
        heading.addWidget(self.open_default)
        self.reveal = self._icon_button('folder', tr("在文件夹中显示"))
        self.reveal.clicked.connect(self._reveal)
        heading.addWidget(self.reveal)
        self.copy_path = QPushButton(tr("复制路径"), self)
        self.copy_path.clicked.connect(lambda: QApplication.clipboard().setText(os.path.abspath(self._path)))
        heading.addWidget(self.copy_path)
        self._update_actions()
        layout.addLayout(heading)
        self.search_bar = QWidget(self)
        search_row = QHBoxLayout(self.search_bar)
        search_row.setContentsMargins(0, 0, 0, 0)
        self.search = QLineEdit(self.search_bar)
        self.search.setClearButtonEnabled(True)
        self.search.setPlaceholderText(tr("搜索文本"))
        self.search.setToolTip('Ctrl+F · F3 / Shift+F3')
        previous = QPushButton(tr("上一个"), self)
        following = QPushButton(tr("下一个"), self)
        search_row.addWidget(self.search)
        search_row.addWidget(previous)
        search_row.addWidget(following)
        self.wrap = QPushButton(tr("自动换行"), self.search_bar)
        self.wrap.setCheckable(True)
        search_row.addWidget(self.wrap)
        self.errors_only = QPushButton(tr("只看错误"), self.search_bar)
        self.errors_only.setCheckable(True)
        self.errors_only.toggled.connect(self._filter_records)
        search_row.addWidget(self.errors_only)
        layout.addWidget(self.search_bar)
        self.search_bar.hide()
        self.search_bar.setEnabled(False)
        self.controls = QWidget(self)
        controls = QHBoxLayout(self.controls)
        controls.setContentsMargins(0, 0, 0, 0)
        self.sheets = QComboBox(self.controls)
        self.sheets.currentIndexChanged.connect(self._show_sheet)
        controls.addWidget(self.sheets)
        self.pdf_previous = QPushButton(tr("上一页"), self.controls)
        self.pdf_next = QPushButton(tr("下一页"), self.controls)
        self.pdf_page = QLabel(self.controls)
        self.pdf_smaller = QPushButton(tr("缩小"), self.controls)
        self.pdf_larger = QPushButton(tr("放大"), self.controls)
        self.pdf_text_button = QPushButton(tr("查看 PDF 文本"), self.controls)
        for widget in (self.pdf_previous, self.pdf_page, self.pdf_next, self.pdf_smaller,
                       self.pdf_larger, self.pdf_text_button):
            controls.addWidget(widget)
        self.hex_tools = QWidget(self.controls)
        pager = QHBoxLayout(self.hex_tools)
        pager.setContentsMargins(0, 0, 0, 0)
        self.hex_previous = QPushButton(tr("上一页"), self.hex_tools)
        self.hex_next = QPushButton(tr("下一页"), self.hex_tools)
        self.hex_page_label = QLabel(self.hex_tools)
        self.hex_offset = QLineEdit(self.hex_tools)
        self.hex_offset.setPlaceholderText(tr("十六进制偏移"))
        self.hex_offset.setToolTip(tr("十六进制偏移，例如 0x1000"))
        self.hex_offset.setMaximumWidth(155)
        self.hex_offset.setMaxLength(18)
        go = QPushButton(tr("跳转"), self.hex_tools)
        for widget in (self.hex_previous, self.hex_page_label, self.hex_next, self.hex_offset, go):
            pager.addWidget(widget)
        self.hex_previous.clicked.connect(lambda: self._request_hex(self._hex_page.start - HEX_PAGE_BYTES))
        self.hex_next.clicked.connect(lambda: self._request_hex(self._hex_page.start + HEX_PAGE_BYTES))
        self.hex_offset.returnPressed.connect(self._jump_hex)
        go.clicked.connect(self._jump_hex)
        controls.addWidget(self.hex_tools)
        self.image_zoom = QPushButton('100%', self.controls)
        self.image_zoom.setToolTip(tr("双击图片切换适应窗口与原始大小"))
        self.image_zoom.clicked.connect(self._toggle_image_zoom)
        controls.addWidget(self.image_zoom)
        controls.addStretch()
        layout.addWidget(self.controls)
        self.controls.hide()
        self.pdf_previous.clicked.connect(lambda: self._change_pdf_page(-1))
        self.pdf_next.clicked.connect(lambda: self._change_pdf_page(1))
        self.pdf_smaller.clicked.connect(lambda: self._change_pdf_zoom(1 / 1.25))
        self.pdf_larger.clicked.connect(lambda: self._change_pdf_zoom(1.25))
        self.pdf_text_button.clicked.connect(self._toggle_pdf_text)
        self.status = QLabel(tr("正在加载预览…"), self)
        self.status.setObjectName('previewStatus')
        self.status.setTextFormat(Qt.PlainText)
        self._notice = ''
        self.status.setWordWrap(True)
        self.text = PreviewTextEdit(self)
        self.text.setReadOnly(True)
        self.wrap.toggled.connect(lambda enabled: self.text.setLineWrapMode(
            QPlainTextEdit.WidgetWidth if enabled else QPlainTextEdit.NoWrap))
        layout.addWidget(self.text, 1)
        self.info_panel = QScrollArea(self)
        self.info_panel.setWidgetResizable(True)
        card = QWidget()
        info_layout = QVBoxLayout(card)
        info_layout.setContentsMargins(24, 18, 24, 18)
        self._info_layout = info_layout
        self.info_icon = QLabel(card)
        info_layout.addWidget(self.info_icon)
        self.info_fields = QFormLayout()
        self.info_fields.setFieldGrowthPolicy(QFormLayout.AllNonFixedFieldsGrow)
        self.info_fields.setVerticalSpacing(10)
        info_layout.addLayout(self.info_fields)
        self.copy_info = QPushButton(tr("复制文件信息"), card)
        self.copy_info.clicked.connect(lambda: QApplication.clipboard().setText(self._details))
        info_layout.addWidget(self.copy_info, 0, Qt.AlignLeft)
        info_layout.addStretch()
        self.info_panel.setWidget(card)
        self.info_panel.hide()
        layout.addWidget(self.info_panel, 1)
        self.state_panel = QWidget(self)
        state_layout = QVBoxLayout(self.state_panel)
        state_layout.setAlignment(Qt.AlignCenter)
        state_layout.setSpacing(10)
        self.state_icon = QLabel(self.state_panel)
        self.state_icon.setAlignment(Qt.AlignCenter)
        self.state_title = QLabel(self.state_panel)
        self.state_title.setObjectName('previewStateTitle')
        self.state_title.setAlignment(Qt.AlignCenter)
        self.state_message = QLabel(self.state_panel)
        self.state_message.setObjectName('previewStateMessage')
        self.state_message.setAlignment(Qt.AlignCenter)
        self.state_message.setWordWrap(True)
        self.state_message.setMinimumWidth(380)
        self.state_message.setMaximumWidth(560)
        self.state_message.setTextFormat(Qt.PlainText)
        self.state_message.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.state_open = QPushButton(tr("用默认程序打开"), self.state_panel)
        self.state_open.clicked.connect(self._open_default)
        self.state_reveal = QPushButton(tr("在文件夹中显示"), self.state_panel)
        self.state_reveal.clicked.connect(self._reveal)
        state_buttons = QHBoxLayout()
        state_buttons.setAlignment(Qt.AlignCenter)
        state_buttons.addWidget(self.state_open)
        state_buttons.addWidget(self.state_reveal)
        for widget in (self.state_icon, self.state_title, self.state_message):
            state_layout.addWidget(widget)
        state_layout.addLayout(state_buttons)
        self.state_panel.hide()
        layout.addWidget(self.state_panel, 1)
        self.thumbnail = QLabel(card)
        self.thumbnail.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        self._info_layout.insertWidget(1, self.thumbnail)
        self.thumbnail.hide()
        self.image = QLabel(self)
        self.image.setAlignment(Qt.AlignCenter)
        self.image_scroll = QScrollArea(self)
        self.image_scroll.setWidgetResizable(True)
        self.image_scroll.setWidget(self.image)
        self.image_scroll.hide()
        layout.addWidget(self.image_scroll, 1)
        self.pdf_canvas = _PdfPageCanvas()
        self.pdf_view = QScrollArea(self)
        self.pdf_view.setWidgetResizable(False)
        self.pdf_view.setAlignment(Qt.AlignHCenter | Qt.AlignTop)
        self.pdf_view.setWidget(self.pdf_canvas)
        self.pdf_view.setAccessibleName(tr("PDF 预览"))
        self.pdf_view.verticalScrollBar().valueChanged.connect(self._pdf_scrolled)
        self.pdf_view.hide()
        layout.addWidget(self.pdf_view, 1)
        self._pdf_timer = QTimer(self)
        self._pdf_timer.setSingleShot(True)
        self._pdf_timer.setInterval(30)
        self._pdf_timer.timeout.connect(self._schedule_pdf_render)

        self.table = QTableWidget(self)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        self.table.setAccessibleName(tr("表格预览"))
        self.table.hide()
        layout.addWidget(self.table, 1)
        self.markdown = _MarkdownBrowser(path, self)
        self.markdown.hide()
        layout.addWidget(self.markdown, 1)
        self.word = _WordBrowser(self)
        self.word.hide()
        layout.addWidget(self.word, 1)
        layout.addWidget(self.status)
        self.search.returnPressed.connect(self.find_next)
        self.search.textChanged.connect(self._reset_search)
        following.clicked.connect(self.find_next)
        previous.clicked.connect(lambda: self.find_next(backward=True))
        shortcut = QShortcut(QKeySequence.Find, self)
        shortcut.activated.connect(self._focus_search)
        self._search_shortcut = shortcut
        self._next_shortcut = QShortcut(QKeySequence('F3'), self, activated=self.find_next)
        self._previous_shortcut = QShortcut(QKeySequence('Shift+F3'), self,
                                            activated=lambda: self.find_next(backward=True))
        self.text.setAccessibleName(tr("文本预览"))
        self.markdown.setAccessibleName(tr("Markdown 预览"))
        self.word.setAccessibleName(tr("文档预览"))
        self.image.setAccessibleName(tr("图片预览"))
        self.info_panel.setAccessibleName(tr("文件信息"))
        self.search.setAccessibleName(tr("搜索文本"))
        self.status.setAccessibleName(tr("预览状态"))
        self.type_badge.setAccessibleName(tr("文件类型"))
        for button in self.findChildren(QPushButton):
            button.setAutoDefault(False)
            if not button.accessibleName():
                button.setAccessibleName(button.toolTip() or button.text())
        self._sibling_loader = _SiblingLoader()
        self._sibling_loader.completed.connect(self._siblings_ready)
        self._start_load()
        _spawn(self._sibling_loader, self._sibling_loader.run, path)
        QApplication.instance().installEventFilter(self)

    def _icon_button(self, icon_name, tooltip):
        button = QPushButton(self)
        button.setObjectName('previewIcon')
        button.setIcon(make_icon(icon_name, theme.color('fg') or '#202020'))
        button.setIconSize(QSize(16, 16))
        button.setToolTip(tooltip)
        button.setAccessibleName(tooltip)
        button.setFocusPolicy(Qt.TabFocus)
        return button

    # -- 加载与切换
    def _start_load(self):
        """异步加载当前文件；代际号保证切换文件后旧结果被丢弃。"""
        self._generation += 1
        loader = _Loader()
        loader.completed.connect(self._on_load_completed)
        loader.failed.connect(self._on_load_failed)
        self._loader = loader
        self._thread = _spawn(loader, loader.run, self._path)

    def _on_load_completed(self, result):
        """绑定方法槽会排队到 GUI 线程；只接受当前加载器的结果，切换文件后的旧结果直接丢弃。"""
        if self.sender() is self._loader:
            self._loaded(result)

    def _on_load_failed(self, message):
        if self.sender() is self._loader:
            self._failed(message)

    def _siblings_ready(self, siblings):
        self._siblings = siblings
        self._update_navigation()

    def _current_sibling_index(self):
        target = os.path.normcase(os.path.abspath(self._path))
        for index, item in enumerate(self._siblings):
            if os.path.normcase(item) == target:
                return index
        return -1

    def _update_navigation(self):
        self._sibling_index = self._current_sibling_index()
        visible = len(self._siblings) > 1 and self._sibling_index >= 0
        for widget in (self.nav_previous, self.nav_next, self.nav_label):
            widget.setVisible(visible)
        if visible:
            self.nav_previous.setEnabled(self._sibling_index > 0)
            self.nav_next.setEnabled(self._sibling_index + 1 < len(self._siblings))
            self.nav_label.setText(f'{self._sibling_index + 1} / {len(self._siblings)}')

    def _update_actions(self):
        exists = os.path.exists(self._path)
        self.open_default.setEnabled(can_open_default(self._path))
        self.open_default.setToolTip(tr("用默认程序打开") if self.open_default.isEnabled()
                                     else tr("出于安全考虑，可执行文件和脚本不提供从预览直接打开"))
        self.reveal.setEnabled(exists)

    def _open_default(self):
        if not can_open_default(self._path):
            return
        try:
            os.startfile(os.path.abspath(self._path))
        except OSError as error:
            debug_print(f"[Preview] open default failed: {error}")
            self.status.setText(tr("预览失败：{}").format(error))

    def _reveal(self):
        path = os.path.abspath(self._path)
        if not os.path.exists(path):
            return
        try:
            subprocess.Popen(['explorer.exe', '/select,', path], close_fds=True)
        except OSError as error:
            debug_print(f"[Preview] reveal failed: {error}")
            self.status.setText(tr("预览失败：{}").format(error))

    def _reset_views(self):
        for widget in (self.text, self.info_panel, self.image_scroll, self.pdf_view, self.table, self.markdown,
                       self.word, self.state_panel, self.thumbnail):
            widget.hide()
        self.search_bar.hide()
        self.search_bar.setEnabled(False)
        self.controls.hide()
        self.errors_only.setChecked(False)
        self.text.clear()
        self.text.set_line_numbers_visible(False)
        self.text.setLineWrapMode(QPlainTextEdit.NoWrap)
        if self._highlighter is not None:
            self._highlighter.setDocument(None)
            self._highlighter = None
        self.markdown.clear()
        self.word.clear()
        self.table.setSortingEnabled(False)
        self.table.clear()
        self.table.setRowCount(0)
        self.table.setColumnCount(0)
        self.sheets.blockSignals(True)
        self.sheets.clear()
        self.sheets.blockSignals(False)
        while self.info_fields.rowCount():
            self.info_fields.removeRow(0)
        self.image.clear()
        self._kind = ''
        self._sheets = []
        self._pdf_index, self._pdf_zoom, self._pdf_count = 0, 1.5, 0
        self._close_pdf_renderer()
        self.pdf_canvas.clear()
        self._pdf_text_loaded = False
        self._pdf_text_mode = False
        self._pdf_text_notice = ''
        self.pdf_text_button.setText(tr("查看 PDF 文本"))
        self.pdf_text_button.setEnabled(True)
        self.search.setPlaceholderText(tr("搜索文本"))
        self.search.clear()
        self._notice = ''
        self._details = ''

    def navigate_to(self, path):
        """在同一窗口切换到另一个文件。"""
        if os.path.normcase(os.path.abspath(path)) == os.path.normcase(os.path.abspath(self._path)):
            return
        self._path = path
        self._generation += 1
        self._thumb_loader = None
        self._reset_views()
        name = os.path.basename(os.path.normpath(path)) or path
        self.setWindowTitle(name)
        self.filename_label.setText(name)
        self.filename_label.setToolTip(path)
        self.setWindowIcon(QFileIconProvider().icon(QFileInfo(path)))
        self.type_badge.setText((tr("文件夹") if os.path.isdir(path)
                                 else os.path.splitext(path)[1].upper().lstrip('.') or tr("文件"))[:16])
        self.markdown.set_path(path)
        self.status.setText(tr("正在加载预览…"))
        self._update_actions()
        self._update_navigation()
        self._start_load()

    def _navigate(self, step):
        if self._sibling_index < 0:
            return
        target = self._sibling_index + step
        if not 0 <= target < len(self._siblings):
            return
        candidate = self._siblings[target]
        if not os.path.exists(candidate):
            self._siblings = [item for item in self._siblings if os.path.exists(item)]
            self._update_navigation()
            return
        self.navigate_to(candidate)

    def _typing_widget_focused(self):
        widget = QApplication.focusWidget()
        return isinstance(widget, (QLineEdit, QAbstractSpinBox, QComboBox))

    def eventFilter(self, obj, event):
        if self._kind == 'pdf' and obj is self.pdf_view.viewport():
            if event.type() == QEvent.Wheel and event.modifiers() & Qt.ControlModifier:
                delta = event.angleDelta().y()
                if delta:
                    self._change_pdf_zoom(1.25 if delta > 0 else 1 / 1.25)
                return True
            if event.type() == QEvent.Resize:
                self._pdf_timer.start()
        if (self._kind == 'pdf' and not self._pdf_text_mode and event.type() == QEvent.KeyPress
                and obj in (self.pdf_view, self.pdf_view.viewport())
                and event.modifiers() == Qt.NoModifier and event.key() in (Qt.Key_PageUp, Qt.Key_PageDown)):
            self._change_pdf_page(-1 if event.key() == Qt.Key_PageUp else 1)
            return True
        if self._kind == 'image' and obj in (self.image, self.image_scroll.viewport()):
            if event.type() == QEvent.MouseButtonDblClick and event.button() == Qt.LeftButton:
                self._toggle_image_zoom()
                return True
            if event.type() == QEvent.Resize and obj is self.image_scroll.viewport():
                self._size_image()
        if event.type() == QEvent.KeyPress:
            if event.key() == Qt.Key_Escape:
                self.close()
                return True
            if (event.key() == Qt.Key_Space and not isinstance(obj, (QLineEdit, QAbstractButton, QComboBox))
                    and event.modifiers() == Qt.NoModifier):
                self.close()
                return True
            if self.isActiveWindow() and not self._typing_widget_focused():
                key, mods = event.key(), event.modifiers()
                step = 0
                if mods == Qt.AltModifier and key in (Qt.Key_Left, Qt.Key_Right):
                    step = -1 if key == Qt.Key_Left else 1
                elif mods == Qt.NoModifier and key in (Qt.Key_PageUp, Qt.Key_PageDown) \
                        and self._kind in NAVIGATION_KINDS:
                    step = -1 if key == Qt.Key_PageUp else 1
                elif mods == Qt.NoModifier and key in (Qt.Key_Left, Qt.Key_Right, Qt.Key_Up, Qt.Key_Down) \
                        and (self._kind in NAVIGATION_KINDS or self._kind == 'state'):
                    step = -1 if key in (Qt.Key_Left, Qt.Key_Up) else 1
                if step:
                    self._navigate(step)
                    return True
        return super().eventFilter(obj, event)

    def keyPressEvent(self, event):
        if (self.search.hasFocus() or self.hex_offset.hasFocus()) and event.key() in (Qt.Key_Return, Qt.Key_Enter):
            event.accept()
            return
        super().keyPressEvent(event)

    def showEvent(self, event):
        super().showEvent(event)
        if not getattr(self, '_faded', False):
            self._faded = True
            self._fade = fade_in(self)

    def closeEvent(self, event):
        self._generation += 1
        self._close_pdf_renderer()

        QApplication.instance().removeEventFilter(self)
        super().closeEvent(event)

    def _show_state(self, icon, title, message, offer_open=True):
        self._kind = 'state'
        self.text.hide()
        self.search_bar.hide()
        self.search_bar.setEnabled(False)
        self.controls.hide()
        for shortcut in (self._search_shortcut, self._previous_shortcut, self._next_shortcut):
            shortcut.setEnabled(False)
        color = theme.color('fg-muted') or '#808080'
        self.state_icon.setPixmap(make_icon(icon, color, 44).pixmap(44, 44))
        self.state_title.setText(title)
        self.state_message.setText(message)
        self.state_open.setVisible(offer_open and can_open_default(self._path))
        self.state_reveal.setVisible(os.path.exists(self._path))
        self.state_panel.show()

    def _load_thumbnail(self):
        loader = _PageLoader()
        loader.completed.connect(self._thumbnail_ready)
        loader.failed.connect(self._thumbnail_failed)
        self._thumb_loader = loader
        _spawn(loader, loader.run, _shell_thumbnail, self._path, ())

    def _thumbnail_ready(self, _request, image):
        if self.sender() is not self._thumb_loader or self._kind != 'media' or image.isNull():
            return
        self.thumbnail.setPixmap(QPixmap.fromImage(image))
        self.thumbnail.setAccessibleName(tr("缩略图"))
        self.thumbnail.show()

    def _thumbnail_failed(self, _request, error):
        debug_print(f"[Preview] thumbnail unavailable: {error}")

    def _loaded(self, result):
        kind, content, notice = result
        self._kind = kind
        self.state_panel.hide()
        self.text.show()
        self._reset_search()
        self._notice = notice
        self.status.setText(notice)
        searchable = kind not in ('image', 'media', 'exe', 'info')
        self.search_bar.setEnabled(searchable)
        self.search_bar.setVisible(searchable)
        for shortcut in (self._search_shortcut, self._previous_shortcut, self._next_shortcut):
            shortcut.setEnabled(searchable)
        self.wrap.setVisible(kind in ('text', 'code'))
        self.wrap.setChecked(kind == 'text')
        self.errors_only.setVisible(kind == 'records')
        csv_table = kind == 'sheet' and os.path.splitext(self._path)[1].lower() in CSV_EXTENSIONS
        self._sheet_notice = notice if csv_table else None
        self.controls.setVisible(kind in ('hex', 'sheet', 'pdf', 'image') and not csv_table)
        self.image_zoom.setVisible(kind == 'image')
        self.hex_tools.setVisible(kind == 'hex')
        self.sheets.setVisible(kind == 'sheet' and not csv_table)
        for widget in (self.pdf_previous, self.pdf_page, self.pdf_next, self.pdf_smaller,
                       self.pdf_larger, self.pdf_text_button):
            widget.setVisible(kind == 'pdf')
        if kind == 'pdf':
            self.text.hide()
            self._show_pdf(content)
        elif kind == 'image':
            self.text.hide()
            image = content
            self.image.setPixmap(QPixmap.fromImage(image))
            self._image_fitted = True
            self._image_full_size = max(image.width(), image.height()) < 3000
            self.image_scroll.setWidgetResizable(False)
            self.image_scroll.setAlignment(Qt.AlignCenter)
            self.image.setScaledContents(True)
            self.image_scroll.show()
            self._size_image()
        elif kind == 'sheet':
            self.text.hide()
            self._sheets = content
            self.sheets.blockSignals(True)
            self.sheets.addItems([sheet[0] for sheet in content])
            self.sheets.blockSignals(False)
            self._show_sheet(0)
            self.table.show()
        elif kind == 'records':
            self._show_records(content)
        elif kind in ('code', 'hex'):
            font = QFontDatabase.systemFont(QFontDatabase.FixedFont)
            font.setPointSizeF(max(10.0, font.pointSizeF()))
            self.text.setFont(font)
            self.text.setLineWrapMode(QPlainTextEdit.NoWrap)
            if kind == 'hex':
                self.search.setPlaceholderText(tr("搜索本页（十六进制 / ASCII）"))
                self._show_hex_page(content)
            else:
                content, spans = content
                self.text.set_line_numbers_visible(True)
                self.text.setPlainText(content)
                self._highlighter = CodeHighlighter(self.text.document(), spans)
        elif kind == 'markdown':
            self.text.hide()
            self.markdown.setMarkdown(content)
            self.markdown.show()
        elif kind == 'word':
            self.text.hide()
            html, images = content
            for url, image in images.items():
                self.word.document().addResource(QTextDocument.ImageResource, QUrl(url), image)
            self.word.setHtml(html)
            self.word.show()
        elif kind in ('media', 'exe', 'info'):
            self.text.hide()
            self.info_icon.setPixmap(self.windowIcon().pixmap(64, 64))
            for label, value in content:
                field = QLabel(value, self.info_panel)
                field.setTextFormat(Qt.PlainText)
                field.setTextInteractionFlags(Qt.TextSelectableByMouse | Qt.TextSelectableByKeyboard)
                field.setWordWrap(True)
                self.info_fields.addRow(label + ':', field)
            self._details = '\n'.join(f'{label}: {value}' for label, value in content)
            self.info_panel.show()
            if kind == 'media':
                self._load_thumbnail()
        elif kind == 'text' and not content:
            self._show_state('empty', tr("没有可显示的内容"), notice or tr("文件为空。"), offer_open=False)
            self.wrap.hide()
        else:
            self.text.setPlainText(content)
            if kind == 'text' and tr("仅显示文件末尾部分。") in notice:
                self.text.moveCursor(QTextCursor.End)
                self.text.ensureCursorVisible()
        self._update_actions()

    def _size_image(self):
        pixmap = self.image.pixmap()
        if pixmap is None:
            return
        fit = self._image_fitted
        policy = Qt.ScrollBarAlwaysOff if fit else Qt.ScrollBarAsNeeded
        self.image_scroll.setHorizontalScrollBarPolicy(policy)
        self.image_scroll.setVerticalScrollBarPolicy(policy)
        size = pixmap.size()
        viewport = self.image_scroll.viewport().size()
        if fit and (size.width() > viewport.width() or size.height() > viewport.height()):
            size.scale(viewport, Qt.KeepAspectRatio)
        self.image.resize(size)
        self.image_zoom.setText('100%' if fit else tr("适应窗口"))

    def _toggle_image_zoom(self):
        if not self.image_zoom.isEnabled():
            return
        if self._image_fitted and not self._image_full_size:
            self.image_zoom.setEnabled(False)
            self.status.setText(tr("正在加载预览…"))
            self._original_loader = _PageLoader()
            self._original_loader.completed.connect(self._original_ready)
            self._original_loader.failed.connect(self._original_failed)
            _spawn(self._original_loader, self._original_loader.run, _read_image, self._path, (True,))
        else:
            self._image_fitted = not self._image_fitted
            self._size_image()

    def _original_ready(self, _request, image):
        self.image.setPixmap(QPixmap.fromImage(image))
        self._image_full_size = True
        self._image_fitted = False
        self.image_zoom.setEnabled(True)
        self._size_image()
        self.status.setText('')

    def _original_failed(self, _request, error):
        self.image_zoom.setEnabled(True)
        self.status.setText(tr("预览失败：{}").format(error))

    def _show_records(self, rows):
        self.text.hide()
        headers = [tr("源行"), tr("记录"), tr("地址 / 参数"), tr("字节数"), tr("数据（HEX）"), tr("检查")]
        self.table.setColumnCount(len(headers))
        self.table.setHorizontalHeaderLabels(headers)
        self.table.verticalHeader().hide()
        self.table.setRowCount(len(rows))
        self.table.setWordWrap(False)
        self.table.setShowGrid(False)
        self.table.setFont(QFontDatabase.systemFont(QFontDatabase.FixedFont))
        roles = {'S0': tr("文件头"), 'S5': tr("记录数"), 'S6': tr("记录数"), '01': tr("文件结束"),
                 '02': tr("段基址"), '04': tr("线性基址")}
        roles.update(dict.fromkeys(('S1', 'S2', 'S3', '00'), tr("数据")))
        roles.update(dict.fromkeys(('S7', 'S8', 'S9', '03', '05'), tr("入口地址")))
        self.errors_only.setEnabled(any(row[-1] != 'OK' for row in rows))
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                item = QTableWidgetItem(f'{value} · {roles[value]}' if c == 1 and value in roles else value)
                if c == 4:
                    item.setToolTip(Qt.convertFromPlainText(value))
                if c == 5 and value != 'OK':
                    item.setForeground(QColor(theme.status_color('#d32f2f')))
                self.table.setItem(r, c, item)
        self.table.resizeColumnsToContents()
        self.table.horizontalHeader().setSectionResizeMode(4, QHeaderView.Stretch)
        self.table.show()

    def _filter_records(self, errors_only):
        self.table.clearSelection()
        self._reset_search()
        for row in range(self.table.rowCount()):
            self.table.setRowHidden(row, errors_only and self.table.item(row, 5).text() == 'OK')

    def _show_hex_page(self, page):
        self._hex_page = page
        self._reset_search()
        self.text.setPlainText(page.text())
        self.hex_tools.setEnabled(True)
        self.hex_previous.setEnabled(page.start > 0)
        self.hex_next.setEnabled(page.start + len(page.data) < page.size)
        pages = max(1, (page.size + HEX_PAGE_BYTES - 1) // HEX_PAGE_BYTES)
        self.hex_page_label.setText(f'{page.start // HEX_PAGE_BYTES + 1} / {pages}')
        self._notice = (f'0x{page.start:X} – 0x{page.start + len(page.data) - 1:X}  ·  '
                        f'{format_file_size(page.size)}') if page.data else tr("空文件")
        self.status.setText(self._notice)

    def _jump_hex(self):
        value = self.hex_offset.text().strip()
        if not re.fullmatch(r'(?:0[xX])?[0-9A-Fa-f]{1,16}', value):
            self.status.setText(tr("请输入十六进制偏移，例如 0x1000。"))
            return
        self._request_hex(int(value, 16))

    def _request_hex(self, offset):
        if not 0 <= offset < self._hex_page.size:
            self.status.setText(tr("偏移超出文件范围。"))
            return
        if self._hex_page.start <= offset < self._hex_page.start + len(self._hex_page.data):
            self._select_hex_row(offset)
            return
        self.hex_tools.setEnabled(False)
        self.status.setText(tr("正在加载预览…"))
        self._hex_loader = _PageLoader()
        self._hex_loader.completed.connect(self._hex_ready)
        self._hex_loader.failed.connect(self._hex_failed)
        _spawn(self._hex_loader, self._hex_loader.run, read_hex_page, self._path, (offset,))

    def _hex_ready(self, request, page):
        self._show_hex_page(page)
        self._select_hex_row(request[0])

    def _select_hex_row(self, offset):
        block = self.text.document().findBlockByNumber(1 + (offset - self._hex_page.start) // 16)
        cursor = QTextCursor(block)
        cursor.select(QTextCursor.LineUnderCursor)
        self.text.setTextCursor(cursor)
        self.text.ensureCursorVisible()
        self.status.setText(self._notice)

    def _hex_failed(self, _request, error):
        self.hex_tools.setEnabled(True)
        self.status.setText(tr("预览失败：{}").format(error))

    def _show_sheet(self, index):
        if not 0 <= index < len(self._sheets):
            return
        self._reset_search()
        _name, rows, columns, cells = self._sheets[index]
        self.table.setSortingEnabled(False)
        self.table.clear()
        self.table.setRowCount(rows)
        self.table.setColumnCount(columns)
        self.table.setHorizontalHeaderLabels([_column_letter(index + 1) for index in range(columns)])
        sortable = self._sheet_notice is not None
        item_class = _SortItem if sortable else QTableWidgetItem
        for row, column, value in cells:
            self.table.setItem(row, column, item_class(value))
        if sortable:
            header = self.table.horizontalHeader()
            header.setSectionsClickable(True)
            header.setSortIndicatorShown(True)
            header.setSortIndicator(-1, Qt.AscendingOrder)
            self.table.setSortingEnabled(True)
            header.setToolTip(tr("点击列标题排序"))
        if self._sheet_notice is None:
            self._notice = (tr("只显示单元格内容；样式、图表和图片可能不同。") + ' ' +
                            tr("每表最多显示前 200 行、50 列，最多 30 个工作表。"))
        else:
            self._notice = self._sheet_notice
            self.table.resizeColumnsToContents()
            for column in range(columns):
                if self.table.columnWidth(column) > 420:
                    self.table.setColumnWidth(column, 420)
        self.status.setText(self._notice)

    def _update_pdf_page_label(self, actual_zoom=None):
        zoom = self._pdf_zoom if actual_zoom is None else actual_zoom
        self.pdf_page.setText(f'{self._pdf_index + 1} / {self._pdf_count}  ·  {round(zoom * 100)}%')
        self.pdf_previous.setEnabled(self._pdf_index > 0)
        self.pdf_next.setEnabled(self._pdf_index + 1 < self._pdf_count)

    def _close_pdf_renderer(self):
        self._pdf_token += 1
        if self._pdf_renderer is not None:
            self._pdf_renderer.close()
            self._pdf_renderer = None

    def _show_pdf(self, content):
        image, count, scale = content[:3]
        if len(content) > 3 and len(content[3]) == count:
            sizes = content[3]
        else:
            sizes = [(image.width() / scale, image.height() / scale)] * count
        self._close_pdf_renderer()
        self._pdf_count, self._pdf_index = count, 0
        renderer = _PdfRenderer(self._path)
        renderer.rendered.connect(self._pdf_page_rendered)
        renderer.failed.connect(self._pdf_page_failed)
        self._pdf_renderer = renderer
        self.pdf_canvas.set_document(sizes, self._pdf_zoom)
        self.pdf_canvas.set_pixmap(0, QPixmap.fromImage(image), scale)
        self.pdf_view.show()
        self.pdf_view.setFocus()
        self.pdf_view.verticalScrollBar().setValue(0)
        self._update_pdf_page_label()
        self._pdf_timer.start()

    def _pdf_render_zoom(self):
        return self._pdf_zoom * max(1.0, self.pdf_view.devicePixelRatioF())

    def _current_pdf_page(self):
        bar = self.pdf_view.verticalScrollBar()
        if bar.maximum() <= 0:
            return min(self._pdf_index, max(0, self._pdf_count - 1))
        if self._pdf_count and bar.value() >= bar.maximum():
            return self._pdf_count - 1
        probe = bar.value() + min(self.pdf_view.viewport().height() // 3, 200)
        return min(self.pdf_canvas.page_at(probe), max(0, self._pdf_count - 1))

    def _pdf_scrolled(self, _value=None):
        if self._kind != 'pdf' or not self._pdf_count:
            return
        index = self._current_pdf_page()
        if index != self._pdf_index:
            self._pdf_index = index
            self._update_pdf_page_label()
        self._pdf_timer.start()

    def _schedule_pdf_render(self):
        if self._kind != 'pdf' or self._pdf_text_mode or self._pdf_renderer is None:
            return
        top = self.pdf_view.verticalScrollBar().value()
        visible = self.pdf_canvas.visible_pages(top, top + self.pdf_view.viewport().height())
        if not visible:
            return
        first, last = visible[0], visible[-1]
        after = list(range(last + 1, min(self._pdf_count, last + 1 + PDF_CACHE_RADIUS)))
        before = list(range(first - 1, max(-1, first - 1 - PDF_CACHE_RADIUS), -1))
        ordered = visible + after + before
        self.pdf_canvas.keep_only(ordered)
        zoom = self._pdf_render_zoom()
        self._pdf_renderer.request(self._pdf_token, zoom,
                                   [index for index in ordered if self.pdf_canvas.needs(index, zoom)])

    def _pdf_page_rendered(self, token, index, zoom, image):
        if token != self._pdf_token or self._kind != 'pdf':
            return
        if math.isclose(zoom, self._pdf_render_zoom(), rel_tol=1e-3) or not self.pdf_canvas.has_pixmap(index):
            self.pdf_canvas.set_pixmap(index, QPixmap.fromImage(image), zoom)

    def _pdf_page_failed(self, token, index, error):
        if token != self._pdf_token or self._kind != 'pdf':
            return
        self.pdf_canvas.mark_failed(index)
        self.status.setText(tr("预览失败：{}").format(error))

    def _scroll_to_pdf_page(self, index):
        self.pdf_view.verticalScrollBar().setValue(max(0, self.pdf_canvas.page_top(index) - PDF_PAGE_GAP // 2))

    def _change_pdf_page(self, delta):
        if not self._pdf_count:
            return
        target = max(0, min(self._pdf_count - 1, self._pdf_index + delta))
        self._scroll_to_pdf_page(target)
        self._pdf_index = target
        self._update_pdf_page_label()
        self._pdf_timer.start()

    def _change_pdf_zoom(self, factor):
        zoom = max(0.5, min(3.0, self._pdf_zoom * factor))
        if math.isclose(zoom, self._pdf_zoom):
            return
        vertical = self.pdf_view.verticalScrollBar()
        horizontal = self.pdf_view.horizontalScrollBar()
        anchor, ratio = 0, 0.0
        if self._pdf_count:
            anchor = self.pdf_canvas.page_at(vertical.value())
            ratio = (vertical.value() - self.pdf_canvas.page_top(anchor)) / self.pdf_canvas.page_height(anchor)
        center = (horizontal.value() + self.pdf_view.viewport().width() / 2) / max(1, self.pdf_canvas.width())
        self._pdf_zoom = zoom
        self.pdf_canvas.set_zoom(zoom)
        if self._pdf_count:
            vertical.setValue(round(self.pdf_canvas.page_top(anchor) + ratio * self.pdf_canvas.page_height(anchor)))
        horizontal.setValue(round(center * self.pdf_canvas.width() - self.pdf_view.viewport().width() / 2))
        self._pdf_index = self._current_pdf_page() if self._pdf_count else 0
        self._update_pdf_page_label()
        self._pdf_timer.start()

    def _focus_search(self):
        if self._kind == 'pdf' and not self._pdf_text_mode:
            self._toggle_pdf_text()
        else:
            self.search.setFocus()

    def _toggle_pdf_text(self):
        if self._pdf_text_mode:
            self._pdf_text_mode = False
            self.text.hide()
            self.pdf_view.show()
            self.pdf_text_button.setText(tr("查看 PDF 文本"))
            self.status.setText('')
            self._pdf_timer.start()
        elif self._pdf_text_loaded:
            self._show_pdf_text()
        else:
            self.pdf_text_button.setEnabled(False)
            self.status.setText(tr("正在加载预览…"))
            self._pdf_text_loader = _Loader()
            self._pdf_text_loader.completed.connect(self._pdf_text_ready)
            self._pdf_text_loader.failed.connect(self._pdf_text_failed)
            self._pdf_text_thread = _spawn(self._pdf_text_loader, self._pdf_text_loader.run_pdf_text, self._path)

    def _pdf_text_ready(self, result):
        _kind, content, notice = result
        self.text.setPlainText(content)
        self._pdf_text_notice = notice
        self._pdf_text_loaded = True
        self.pdf_text_button.setEnabled(True)
        self._show_pdf_text()
        if self.search.text():
            self.find_next(backward=self._pdf_search_backward)
        self._pdf_search_backward = False

    def _pdf_text_failed(self, error):
        self.pdf_text_button.setEnabled(True)
        self.status.setText(tr("预览失败：{}").format(error))

    def _show_pdf_text(self):
        self._pdf_text_mode = True
        self.pdf_view.hide()
        self.text.show()
        self.pdf_text_button.setText(tr("查看 PDF 页面"))
        self.status.setText(self._pdf_text_notice)
        self.search.setFocus()

    def _failed(self, message):
        self.status.setText('')
        self._show_state('warning', tr("无法预览此文件"), message)
        self._notice = ''
        self._update_actions()

    def _reset_search(self):
        self._search_fresh = True

    def find_next(self, backward=False):
        query = self.search.text()
        if not query:
            return
        if self._kind in ('sheet', 'records'):
            matches = sorted((item for item in self.table.findItems(query, Qt.MatchContains)
                              if not self.table.isRowHidden(item.row())), key=lambda item: (item.row(), item.column()))
            if not matches:
                self.status.setText(' '.join(filter(None, (self._notice, tr("未找到匹配内容。")))))
                return
            current = self.table.currentItem()
            position = (matches.index(current) if not self._search_fresh and current in matches
                        else (-1 if not backward else 0))
            self.table.setCurrentItem(matches[(position + (-1 if backward else 1)) % len(matches)])
            self._search_fresh = False
            self.status.setText(self._notice)
            return
        if self._kind == 'pdf' and not self._pdf_text_mode:
            self._pdf_search_backward = backward
            if self.pdf_text_button.isEnabled():
                self._toggle_pdf_text()
            if not self._pdf_text_mode:
                return
        target = self.markdown if self._kind == 'markdown' else self.word if self._kind == 'word' else self.text
        if self._search_fresh:
            cursor = target.textCursor()
            cursor.movePosition(cursor.End if backward else cursor.Start)
            target.setTextCursor(cursor)
            self._search_fresh = False
        flags = QTextDocument.FindBackward if backward else QTextDocument.FindFlags()
        if not target.find(query, flags):
            cursor = target.textCursor()
            cursor.movePosition(cursor.End if backward else cursor.Start)
            target.setTextCursor(cursor)
            if not target.find(query, flags):
                notice = self._pdf_text_notice if self._kind == 'pdf' else self._notice
                self.status.setText(' '.join(filter(None, (notice, tr("未找到匹配内容。")))))
                return
        self.status.setText(self._pdf_text_notice if self._kind == 'pdf' else self._notice)


def _parent_alive(pid):
    try:
        kernel32 = ctypes.windll.kernel32
        handle = kernel32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
        if not handle:
            return False
        try:
            code = ctypes.wintypes.DWORD()
            return bool(kernel32.GetExitCodeProcess(handle, ctypes.byref(code))) and code.value == 259
        finally:
            kernel32.CloseHandle(handle)
    except (AttributeError, OSError):
        return True


class _PreviewServer(QObject):
    """常驻预览进程：监听本地命名管道，每个请求打开一个预览窗口；主程序退出后自动结束。"""

    def __init__(self, name, parent_pid):
        super().__init__()
        from PyQt5.QtNetwork import QLocalServer
        self._dialogs = set()
        self._buffers = {}
        self._server = QLocalServer(self)
        self._server.setSocketOptions(QLocalServer.UserAccessOption)
        if not self._server.listen(name):
            raise RuntimeError(f'Cannot listen on preview pipe: {self._server.errorString()}')
        self._server.newConnection.connect(self._accept)
        self._parent_pid = parent_pid
        self._watchdog = QTimer(self)
        self._watchdog.timeout.connect(self._check_parent)
        self._watchdog.start(3000)

    def _check_parent(self):
        if not _parent_alive(self._parent_pid):
            QApplication.quit()

    def _accept(self):
        while self._server.hasPendingConnections():
            socket = self._server.nextPendingConnection()
            self._buffers[socket] = bytearray()
            socket.readyRead.connect(lambda socket=socket: self._read(socket))
            socket.disconnected.connect(lambda socket=socket: self._drop(socket))

    def _drop(self, socket):
        self._buffers.pop(socket, None)
        socket.deleteLater()

    def _read(self, socket):
        from .preview_host import MAX_REQUEST_BYTES, decode_request
        buffer = self._buffers.get(socket)
        if buffer is None:
            return
        buffer.extend(bytes(socket.readAll()))
        if len(buffer) > MAX_REQUEST_BYTES:
            socket.abort()
            return
        if not buffer.endswith(b'\n'):
            return
        try:
            message = decode_request(buffer)
            self.open(message)
            socket.write(b'ok\n')
        except Exception as error:
            debug_print(f"[PreviewServer] request failed: {type(error).__name__}: {error}")
            socket.write(b'error\n')
        socket.flush()
        socket.disconnectFromServer()

    def open(self, message):
        global _ADVANCED_DOCUMENT_PREVIEW_ENABLED
        path = message.get('path')
        if not isinstance(path, str) or not path or '\x00' in path or len(path) > 32768:
            raise ValueError('Invalid preview path')
        _ADVANCED_DOCUMENT_PREVIEW_ENABLED = bool(message.get('documents', True))
        _set_app_language(str(message.get('language') or 'zh'))
        theme.set_theme(str(message.get('theme') or 'system'))
        # 同一时间只保留一个预览窗口（与一次性进程的行为一致）：已打开时直接切换文件。
        dialog = next((item for item in self._dialogs if item.isVisible()), None)
        if dialog is not None:
            dialog.navigate_to(path)
            if dialog.isMinimized():
                dialog.showNormal()
        else:
            dialog = PreviewDialog(path)
            dialog.setAttribute(Qt.WA_DeleteOnClose, True)
            self._dialogs.add(dialog)
            dialog.destroyed.connect(lambda _obj=None, dialog=dialog: self._dialogs.discard(dialog))
        dialog.show()
        theme.apply_window_frame(dialog)
        dialog.raise_()
        dialog.activateWindow()
        return dialog


def _create_preview_app():
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    app = QApplication(sys.argv[:1])
    from PyQt5.QtGui import QFont
    app.setFont(QFont("Microsoft YaHei UI", 9))
    return app


def server_main(argv):
    if len(argv) != 2 or not argv[1].isdigit():
        raise ValueError('Expected --preview-server NAME PARENT_PID')
    app = _create_preview_app()
    app.setQuitOnLastWindowClosed(False)
    server = _PreviewServer(argv[0], int(argv[1]))
    # 预热：提前导入语法高亮等较重模块，让第一次空格预览也足够快。
    QTimer.singleShot(0, lambda: highlight_spans('warmup.py', 'pass\n'))
    exit_code = app.exec_()
    del server
    sys.exit(exit_code)


def main():
    if len(sys.argv) not in (5, 6):
        raise ValueError('Expected --preview PATH LANGUAGE THEME [DOCUMENT_PREVIEW_ENABLED]')
    global _ADVANCED_DOCUMENT_PREVIEW_ENABLED
    if len(sys.argv) == 6:
        if sys.argv[5] not in ('0', '1'):
            raise ValueError('DOCUMENT_PREVIEW_ENABLED must be 0 or 1.')
        _ADVANCED_DOCUMENT_PREVIEW_ENABLED = sys.argv[5] == '1'
    _set_app_language(sys.argv[3])
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    app = QApplication(sys.argv[:1])
    from PyQt5.QtGui import QFont
    app.setFont(QFont("Microsoft YaHei UI", 9))
    theme.set_theme(sys.argv[4])
    dialog = PreviewDialog(sys.argv[2])
    dialog.show()
    theme.apply_window_frame(dialog)
    dialog.raise_()
    dialog.activateWindow()
    sys.exit(app.exec_())
