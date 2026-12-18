"""复制/移动目录链接（Junction）时复制链接本身，不展开、不跟随。"""

import os
import tempfile
import unittest
from pathlib import Path

from PyQt5.QtWidgets import QApplication

from tabexplorer.fileops import FileBatchOpWorker


def _is_junction(path):
    return bool(getattr(os.lstat(path), 'st_file_attributes', 0) & 0x400)


class DirectoryLinkCopyTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        self._temp = tempfile.TemporaryDirectory()
        self.root = Path(self._temp.name)
        self.addCleanup(self._temp.cleanup)
        self.target = self.root / 'real'
        self.target.mkdir()
        (self.target / 'data.txt').write_text('payload', encoding='utf-8')
        self.destination = self.root / 'dest'
        self.destination.mkdir()

    def _junction(self, link):
        import _winapi
        try:
            _winapi.CreateJunction(str(self.target), str(link))
        except (AttributeError, OSError) as error:
            self.skipTest(f'cannot create junction: {error}')

    def test_copy_top_level_junction_recreates_link(self):
        link = self.root / 'link'
        self._junction(link)
        worker = FileBatchOpWorker('copy', [str(link)], str(self.destination), max_workers=1)
        worker.run()
        copied = self.destination / 'link'
        self.assertEqual(worker.fail_count, 0)
        self.assertTrue(_is_junction(copied))
        self.assertEqual((copied / 'data.txt').read_text(encoding='utf-8'), 'payload')

    def test_copy_directory_containing_loop_junction_does_not_recurse(self):
        folder = self.root / 'folder'
        folder.mkdir()
        (folder / 'a.txt').write_text('a', encoding='utf-8')
        import _winapi
        try:
            _winapi.CreateJunction(str(folder), str(folder / 'loop'))
        except (AttributeError, OSError) as error:
            self.skipTest(f'cannot create junction: {error}')
        worker = FileBatchOpWorker('copy', [str(folder)], str(self.destination), max_workers=1)
        worker.run()
        copied = self.destination / 'folder'
        self.assertEqual(worker.fail_count, 0)
        self.assertEqual((copied / 'a.txt').read_text(encoding='utf-8'), 'a')
        self.assertTrue(_is_junction(copied / 'loop'))
        self.assertEqual(os.path.normcase(os.path.realpath(copied / 'loop')),
                         os.path.normcase(os.path.realpath(folder)))

    def test_move_junction_across_names_keeps_target_contents(self):
        link = self.root / 'link'
        self._junction(link)
        worker = FileBatchOpWorker('copy', [str(link)], str(self.destination), max_workers=1)
        moved = self.destination / 'moved'
        worker._recreate_dir_link(str(link), str(moved))
        os.rmdir(link)
        self.assertFalse(os.path.lexists(link))
        self.assertTrue(_is_junction(moved))
        self.assertTrue((self.target / 'data.txt').exists())


if __name__ == '__main__':
    unittest.main()
