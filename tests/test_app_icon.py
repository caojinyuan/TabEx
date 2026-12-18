import os
import struct
import tempfile
import unittest

from PyQt5.QtGui import QImage
from PyQt5.QtWidgets import QApplication

from tabexplorer.app_icon import ICON_SIZES, PNG_SIZE, render_icon_image, write_ico, write_png


class AppIconTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_every_size_renders_with_transparent_corners_and_opaque_center(self):
        for size in ICON_SIZES:
            with self.subTest(size=size):
                image = render_icon_image(size)
                self.assertEqual((image.width(), image.height()), (size, size))
                self.assertEqual(image.pixelColor(0, 0).alpha(), 0)
                self.assertEqual(image.pixelColor(size // 2, size // 2).alpha(), 255)

    def test_artwork_fills_its_cell_at_every_size(self):
        for size in ICON_SIZES:
            with self.subTest(size=size):
                image = render_icon_image(size)
                xs = [x for x in range(size) for y in range(size) if image.pixelColor(x, y).alpha() > 40]
                self.assertGreaterEqual(max(xs) - min(xs) + 1, int(size * 0.94))

    def test_windows_dpi_sizes_are_all_provided(self):
        self.assertTrue({16, 20, 24, 28, 32, 40, 48, 64, 96, 128, 256}.issubset(ICON_SIZES))

    def test_small_sizes_use_simplified_mark(self):
        large = render_icon_image(32)
        small = render_icon_image(16)
        self.assertEqual(small.width(), 16)
        self.assertNotEqual(large.pixelColor(16, 16), small.pixelColor(8, 8))

    @staticmethod
    def _decode_frame(data, length, offset):
        """还原 ICO 帧：PNG 直接解码；BMP 帧按 BITMAPINFOHEADER 重组像素（自下而上、BGRA）。"""
        blob = data[offset:offset + length]
        if blob[:8] == b'\x89PNG\r\n\x1a\n':
            return 'PNG', QImage.fromData(blob, 'PNG').convertToFormat(QImage.Format_ARGB32)
        header_size, width, double_height, planes, bits = struct.unpack_from('<IiiHH', blob, 0)
        height = double_height // 2
        assert (header_size, planes, bits) == (40, 1, 32)
        stride = width * 4
        pixels = blob[header_size:header_size + stride * height]
        rows = [pixels[row * stride:(row + 1) * stride] for row in range(height)]
        image = QImage(b''.join(reversed(rows)), width, height, stride, QImage.Format_ARGB32).copy()
        return 'BMP', image

    def test_ico_file_contains_all_sizes_as_valid_frames(self):
        with tempfile.TemporaryDirectory() as directory:
            path = write_ico(os.path.join(directory, 'TabEx.ico'))
            data = open(path, 'rb').read()
        reserved, kind, count = struct.unpack_from('<HHH', data, 0)
        self.assertEqual((reserved, kind, count), (0, 1, len(ICON_SIZES)))
        sizes = []
        for index in range(count):
            width, _h, _c, _r, _planes, bits, length, offset = struct.unpack_from('<BBBBHHII', data, 6 + 16 * index)
            fmt, frame = self._decode_frame(data, length, offset)
            self.assertFalse(frame.isNull())
            self.assertEqual(frame.width(), width or 256)
            self.assertEqual(fmt, 'PNG' if frame.width() >= 256 else 'BMP')
            self.assertEqual(bits, 32)
            sizes.append(frame.width())
        self.assertEqual(sizes, list(ICON_SIZES))

    def test_repository_ico_is_in_sync_with_the_drawing_code(self):
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        with open(os.path.join(root, 'icons', 'TabEx.ico'), 'rb') as handle:
            data = handle.read()
        count = struct.unpack_from('<H', data, 4)[0]
        self.assertEqual(count, len(ICON_SIZES))
        for index, size in enumerate(ICON_SIZES):
            _w, _h, _c, _r, _p, _b, length, offset = struct.unpack_from('<BBBBHHII', data, 6 + 16 * index)
            _fmt, stored = self._decode_frame(data, length, offset)
            fresh = render_icon_image(size).convertToFormat(QImage.Format_ARGB32)
            self.assertEqual(stored.size(), fresh.size())
            self.assertEqual(stored, fresh, f'icons/TabEx.ico is stale at {size}px; run python icons/generate_icon.py')

    def test_png_export_is_a_high_resolution_square(self):
        with tempfile.TemporaryDirectory() as directory:
            path = write_png(os.path.join(directory, 'TabEx.png'))
            image = QImage(path)
        self.assertEqual((image.width(), image.height()), (PNG_SIZE, PNG_SIZE))
        self.assertEqual(image.pixelColor(0, 0).alpha(), 0)

    def test_app_icon_is_built_once_and_shared(self):
        from tabexplorer.app_icon import build_app_icon
        first = build_app_icon()
        self.assertIs(first, build_app_icon())
        available = {size.width() for size in first.availableSizes()}
        self.assertTrue({16, 24, 32, 48, 256}.issubset(available))


if __name__ == '__main__':
    unittest.main()
