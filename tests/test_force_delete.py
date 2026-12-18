"""强制删除：只读/隐藏/系统属性、目录链接不跟随、受保护位置、被占用时报告占用程序与提权回退。"""

import ctypes
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from PyQt5.QtWidgets import QApplication

from tabexplorer import force_delete
from tabexplorer.fileops import FileBatchOpWorker

FILE_ATTRIBUTE_READONLY, FILE_ATTRIBUTE_HIDDEN, FILE_ATTRIBUTE_SYSTEM = 0x1, 0x2, 0x4


def _set_attributes(path, attributes):
    ctypes.windll.kernel32.SetFileAttributesW(str(path), attributes)


class ForceDeleteTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        self._temp = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        self.addCleanup(self._temp.cleanup)
        self.root = Path(self._temp.name)

    def test_readonly_hidden_system_tree_is_deleted(self):
        tree = self.root / 'tree'
        (tree / 'sub' / 'deep').mkdir(parents=True)
        files = [tree / 'a.txt', tree / 'sub' / 'b.bin', tree / 'sub' / 'deep' / 'c.dat']
        for item in files:
            item.write_bytes(b'x')
            _set_attributes(item, FILE_ATTRIBUTE_READONLY | FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM)
        _set_attributes(tree / 'sub', FILE_ATTRIBUTE_READONLY)
        single = self.root / 'single.txt'
        single.write_text('y', encoding='utf-8')
        _set_attributes(single, FILE_ATTRIBUTE_READONLY)
        result = force_delete.delete_paths([str(tree), str(single)])
        self.assertEqual(result.status, {str(tree): 'deleted', str(single): 'deleted'})
        self.assertFalse(tree.exists())
        self.assertFalse(single.exists())

    def test_junction_inside_tree_is_removed_without_touching_target(self):
        import _winapi
        target = self.root / 'target'
        target.mkdir()
        (target / 'keep.txt').write_text('keep', encoding='utf-8')
        tree = self.root / 'tree'
        tree.mkdir()
        try:
            _winapi.CreateJunction(str(target), str(tree / 'link'))
            _winapi.CreateJunction(str(target), str(self.root / 'toplink'))
        except OSError as error:
            self.skipTest(f'cannot create junction: {error}')
        result = force_delete.delete_paths([str(tree), str(self.root / 'toplink')])
        self.assertEqual(set(result.status.values()), {'deleted'})
        self.assertFalse(tree.exists())
        self.assertFalse(os.path.lexists(self.root / 'toplink'))
        self.assertEqual((target / 'keep.txt').read_text(encoding='utf-8'), 'keep')

    def test_protected_locations_are_refused(self):
        drive = os.path.splitdrive(str(self.root))[0] + '\\'
        system_root = os.environ.get('SystemRoot', r'C:\Windows')
        for path in (drive, system_root, os.path.join(system_root, 'System32'), os.environ['USERPROFILE']):
            self.assertTrue(force_delete.protected_reason(path), path)
        self.assertIsNone(force_delete.protected_reason(str(self.root / 'anything')))
        result = force_delete.delete_paths([system_root])
        self.assertEqual(result.status[system_root], 'protected')

    def test_locked_file_reports_owner_and_requests_elevation_once(self):
        locked = self.root / 'locked.txt'
        locked.write_text('busy', encoding='utf-8')
        free = self.root / 'free.txt'
        free.write_text('free', encoding='utf-8')
        import win32file
        handle = win32file.CreateFile(str(locked), win32file.GENERIC_READ, 0, None, win32file.OPEN_EXISTING, 0, None)
        self.addCleanup(handle.Close)
        apps = force_delete.locking_processes([str(locked)])
        self.assertTrue(apps)
        worker = FileBatchOpWorker('force_delete', [str(locked), str(free)])
        results = []
        worker.completed.connect(lambda *args: results.append(args))
        with patch.object(force_delete, 'is_admin', return_value=False), \
                patch.object(force_delete, 'run_elevated', return_value=None) as elevate:
            worker.run()
        elevate.assert_called_once()
        self.assertEqual(elevate.call_args.args[0], [str(locked)])
        self.assertFalse(free.exists())
        self.assertTrue(locked.exists())
        op, ok, failed, errors = results[0]
        self.assertEqual((op, ok, failed), ('force_delete', 1, 1))
        self.assertIn(apps[0], errors[0])

    def test_elevated_result_is_merged(self):
        locked = str(self.root / 'x.txt')
        result = force_delete.ForceDeleteResult()
        result.status[locked] = 'failed'
        result.errors[locked] = [(locked, force_delete.ERROR_ACCESS_DENIED, 'denied')]
        self.assertEqual(result.needs_elevation(), [locked])
        result.merge_json({'status': {locked: 'reboot'}, 'errors': {}, 'reboot': [locked]})
        self.assertEqual(result.status[locked], 'reboot')
        self.assertEqual(result.reboot, [locked])
        self.assertEqual(result.needs_elevation(), [])


if __name__ == '__main__':
    unittest.main()
