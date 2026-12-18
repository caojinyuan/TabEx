import os
import struct
import tempfile
import unittest

from PyQt5.QtGui import QImage
from PyQt5.QtWidgets import QApplication

from tabexplorer.app_icon import ICON_SIZES, render_icon_image, write_ico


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

    def test_small_sizes_use_simplified_mark(self):
        large = render_icon_image(32)
        small = render_icon_image(16)
        self.assertEqual(small.width(), 16)
        self.assertNotEqual(large.pixelColor(16, 16), small.pixelColor(8, 8))

    def test_ico_file_contains_all_sizes_as_valid_png_frames(self):
        with tempfile.TemporaryDirectory() as directory:
            path = write_ico(os.path.join(directory, 'TabEx.ico'))
            data = open(path, 'rb').read()
        reserved, kind, count = struct.unpack_from('<HHH', data, 0)
        self.assertEqual((reserved, kind, count), (0, 1, len(ICON_SIZES)))
        sizes = []
        for index in range(count):
            width, height, _c, _r, _planes, bits, length, offset = struct.unpack_from('<BBBBHHII', data, 6 + 16 * index)
            frame = QImage.fromData(data[offset:offset + length], 'PNG')
            self.assertFalse(frame.isNull())
            self.assertEqual(frame.width(), width or 256)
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
            stored = QImage.fromData(data[offset:offset + length], 'PNG').convertToFormat(QImage.Format_ARGB32)
            fresh = render_icon_image(size).convertToFormat(QImage.Format_ARGB32)
            self.assertEqual(stored.size(), fresh.size())
            self.assertEqual(stored, fresh, f'icons/TabEx.ico is stale at {size}px; run python icons/generate_icon.py')


if __name__ == '__main__':
    unittest.main()
