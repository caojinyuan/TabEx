"""常驻预览进程：请求编解码、进程内服务端处理与客户端投递、失败回退。"""

import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock

from PyQt5.QtCore import QCoreApplication, QThread
from PyQt5.QtWidgets import QApplication

from tabexplorer import preview, preview_host


class PreviewHostTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def test_request_roundtrip_and_size_limit(self):
        message = {'path': 'C:\\中文\\a.txt', 'language': 'zh', 'theme': 'system', 'documents': True}
        self.assertEqual(preview_host.decode_request(preview_host.encode_request(message)), message)
        with self.assertRaises(ValueError):
            preview_host.encode_request({'path': 'x' * (preview_host.MAX_REQUEST_BYTES + 1)})

    def test_send_returns_false_when_not_running(self):
        host = preview_host.PreviewHost(popen=Mock())
        self.assertFalse(host.open('a', 'zh', 'system', False))

    def test_server_opens_and_reuses_single_dialog(self):
        directory = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        self.addCleanup(directory.cleanup)
        first, second = Path(directory.name) / 'a.txt', Path(directory.name) / 'b.txt'
        first.write_text('one', encoding='utf-8')
        second.write_text('two', encoding='utf-8')
        server = preview._PreviewServer(f'TabExPreviewTest-{os.getpid()}', os.getpid())
        self.addCleanup(server._server.close)
        dialog = server.open({'path': str(first), 'language': 'zh', 'theme': 'system'})
        self.addCleanup(dialog.close)
        again = server.open({'path': str(second), 'language': 'zh', 'theme': 'system'})
        self.assertIs(dialog, again)
        self.assertEqual(dialog._path, str(second))
        with self.assertRaises(ValueError):
            server.open({'path': ''})

    def test_client_delivers_request_to_server(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / 'c.txt'
            path.write_text('three', encoding='utf-8')
            name = f'TabExPreviewPipe-{os.getpid()}'
            server = preview._PreviewServer(name, os.getpid())
            self.addCleanup(server._server.close)
            opened = []
            server.open = lambda message: opened.append(message['path'])
            host = preview_host.PreviewHost(popen=Mock())
            host._name = name
            host._process = Mock(pid=os.getpid(), poll=Mock(return_value=None))
            result = {}

            class Client(QThread):
                def run(self):
                    result['ok'] = host.open(str(path), 'en', 'system', True)

            client = Client()
            client.start()
            while not client.wait(10):
                QCoreApplication.processEvents()
            QCoreApplication.processEvents()
            self.assertTrue(result['ok'])
            self.assertEqual(opened, [str(path)])


if __name__ == '__main__':
    unittest.main()
