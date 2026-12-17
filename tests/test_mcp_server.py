import json
import os
from pathlib import Path
import tempfile
import threading
import time
import types
import unittest
from urllib.error import HTTPError
from urllib.request import Request, urlopen
from unittest.mock import patch

from PyQt5.QtCore import QObject
from PyQt5.QtWidgets import QApplication
from tabexplorer.mcp_server import McpHttpService, McpToolService, McpUiBridge


class McpToolServiceTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)
        (self.root / "sub").mkdir()
        (self.root / "sub" / "notes.txt").write_text("hello MCP", encoding="utf-8")
        self.service = McpToolService(lambda: {"active_directory": str(self.root)})

    def test_lists_and_reads_only_paths_under_active_directory(self):
        listing = json.loads(self.service.call_tool("list_folder", {}))
        self.assertEqual([entry["name"] for entry in listing["entries"]], ["sub"])

        content = json.loads(self.service.call_tool("read_file", {"path": "sub/notes.txt"}))
        self.assertEqual(content["content"], "hello MCP")

        with self.assertRaisesRegex(ValueError, "outside"):
            self.service.call_tool("read_file", {"path": "../outside.txt"})

    def test_search_is_bounded_and_unknown_tools_are_rejected(self):
        result = json.loads(self.service.call_tool("search", {"query": "notes"}))
        self.assertEqual(result["results"], ["sub\\notes.txt"] if os.name == "nt" else ["sub/notes.txt"])
        with self.assertRaisesRegex(ValueError, "Unknown tool"):
            self.service.call_tool("delete", {"path": "sub/notes.txt"})

    def test_binary_files_are_not_returned_as_text(self):
        (self.root / "binary.dat").write_bytes(b"\x00\x01\x02")
        with self.assertRaisesRegex(ValueError, "Binary"):
            self.service.call_tool("read_file", {"path": "binary.dat"})

    def test_reads_gbk_text(self):
        (self.root / "legacy.txt").write_bytes("中文内容".encode("gbk"))
        content = json.loads(self.service.call_tool("read_file", {"path": "legacy.txt"}))
        self.assertEqual(content["content"], "中文内容")

    def test_search_content_returns_matching_lines_and_skips_binary_files(self):
        (self.root / "legacy.txt").write_bytes("第一行\n中文内容".encode("gbk"))
        (self.root / "binary.dat").write_bytes(b"hello\x00MCP")
        result = json.loads(self.service.call_tool("search_content", {"query": "中文"}))
        self.assertEqual(result["results"], [
            {"path": "legacy.txt", "line": 2, "text": "中文内容", "line_truncated": False},
        ])
        self.assertEqual(result["skipped_files"], 1)

    def test_search_content_enforces_scope_and_limits(self):
        with self.assertRaisesRegex(ValueError, "outside"):
            self.service.call_tool("search_content", {"query": "hello", "path": ".."})
        with self.assertRaisesRegex(ValueError, "limit"):
            self.service.call_tool("search_content", {"query": "hello", "limit": 0})
        (self.root / "sub" / "notes.txt").write_text("hello\nhello again", encoding="utf-8")
        result = json.loads(self.service.call_tool("search_content", {"query": "HELLO", "limit": 1}))
        self.assertEqual(len(result["results"]), 1)
        self.assertTrue(result["truncated"])

    def test_search_content_reports_skipped_oversized_files(self):
        with patch("tabexplorer.mcp_server._MAX_CONTENT_FILE_BYTES", 4):
            result = json.loads(self.service.call_tool("search_content", {"query": "hello"}))
        self.assertEqual(result["results"], [])
        self.assertEqual(result["skipped_files"], 1)

    def test_search_content_reports_total_byte_limit(self):
        with patch("tabexplorer.mcp_server._MAX_CONTENT_TOTAL_BYTES", 4):
            result = json.loads(self.service.call_tool("search_content", {"query": "hello"}))
        self.assertTrue(result["truncated"])
        self.assertEqual(result["scanned_bytes"], 0)

    def test_search_content_does_not_follow_external_symlinks(self):
        with tempfile.TemporaryDirectory() as outside:
            Path(outside, "secret.txt").write_text("needle", encoding="utf-8")
            try:
                os.symlink(outside, self.root / "link", target_is_directory=True)
            except OSError as error:
                self.skipTest(f"Creating symlinks is unavailable: {error}")
            result = json.loads(self.service.call_tool("search_content", {"query": "needle"}))
            self.assertEqual(result["results"], [])

    def test_truncated_utf8_at_character_boundary_remains_readable(self):
        (self.root / "unicode.txt").write_text("中X", encoding="utf-8")
        content = json.loads(self.service.call_tool(
            "read_file", {"path": "unicode.txt", "max_bytes": 1}
        ))
        self.assertTrue(content["truncated"])
        self.assertEqual(content["content"], "\ufffd")


class McpUiBridgeTests(unittest.TestCase):
    def test_context_is_read_on_qt_thread(self):
        qt = QApplication.instance() or QApplication([])

        class FakeWindow(QObject):
            def get_active_pane(self):
                return types.SimpleNamespace(current_path=os.getcwd())

        window = FakeWindow()
        bridge = McpUiBridge(window)
        results = []
        worker = threading.Thread(target=lambda: results.append(bridge.get_context()))
        worker.start()
        deadline = time.monotonic() + 2
        while worker.is_alive() and time.monotonic() < deadline:
            qt.processEvents()
            time.sleep(0.01)
        worker.join(timeout=1)
        self.assertFalse(worker.is_alive())
        self.assertEqual(results, [{"active_directory": os.path.realpath(os.getcwd())}])


class McpHttpServiceTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory()
        self.addCleanup(self.temporary.cleanup)
        Path(self.temporary.name, "readme.txt").write_text("TabEx MCP", encoding="utf-8")
        self.token = "test-token-" + ("x" * 32)
        self.server = McpHttpService(
            "127.0.0.1", 0, self.token,
            McpToolService(lambda: {"active_directory": self.temporary.name}),
        )
        host, port = self.server.start()
        self.addCleanup(self.server.stop)
        self.url = f"http://{host}:{port}/mcp"

    def post(self, payload, token=None):
        headers = {"Content-Type": "application/json"}
        if token:
            headers["Authorization"] = f"Bearer {token}"
        request = Request(self.url, data=json.dumps(payload).encode("utf-8"), headers=headers)
        with urlopen(request, timeout=3) as response:
            self.response_headers = response.headers
            return response.status, json.loads(response.read().decode("utf-8"))

    def test_requires_bearer_token(self):
        with self.assertRaises(HTTPError) as error:
            self.post({"jsonrpc": "2.0", "id": 1, "method": "ping"})
        self.assertEqual(error.exception.code, 401)

    def test_streamable_http_initialization_and_tool_call(self):
        status, initialized = self.post({
            "jsonrpc": "2.0",
            "id": 1,
            "method": "initialize",
            "params": {"protocolVersion": "2025-03-26", "capabilities": {}, "clientInfo": {"name": "test"}},
        }, self.token)
        self.assertEqual(status, 200)
        self.assertEqual(initialized["result"]["protocolVersion"], "2025-03-26")
        self.assertEqual(self.response_headers.get("MCP-Protocol-Version"), "2025-03-26")

        _, tools = self.post({"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}}, self.token)
        self.assertIn("read_file", [tool["name"] for tool in tools["result"]["tools"]])
        self.assertIn("search_content", [tool["name"] for tool in tools["result"]["tools"]])

        _, result = self.post({
            "jsonrpc": "2.0",
            "id": 3,
            "method": "tools/call",
            "params": {"name": "read_file", "arguments": {"path": "readme.txt"}},
        }, self.token)
        self.assertFalse(result["result"]["isError"])
        self.assertIn("TabEx MCP", result["result"]["content"][0]["text"])
        _, result = self.post({
            "jsonrpc": "2.0",
            "id": 4,
            "method": "tools/call",
            "params": {"name": "search_content", "arguments": {"query": "MCP"}},
        }, self.token)
        self.assertFalse(result["result"]["isError"])
        matches = json.loads(result["result"]["content"][0]["text"])["results"]
        self.assertEqual(matches[0]["path"], "readme.txt")

    def test_headless_configuration_requires_loopback_and_token(self):
        from tabexplorer.mcp_server import main
        with self.assertRaises(SystemExit):
            main(["--root", self.temporary.name, "--host", "0.0.0.0"])
        with patch.dict(os.environ, {"TABEX_MCP_TOKEN": ""}):
            self.assertEqual(main(["--root", self.temporary.name]), 1)

    def test_path_escape_returns_tool_error(self):
        _, result = self.post({
            "jsonrpc": "2.0",
            "id": 1,
            "method": "tools/call",
            "params": {"name": "list_folder", "arguments": {"path": ".."}},
        }, self.token)
        self.assertTrue(result["result"]["isError"])


class McpTokenPersistenceTests(unittest.TestCase):
    def test_token_is_encrypted_in_config_and_restored_for_current_user(self):
        from tabexplorer.persistence import ConfigStore
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "config.json"
            store = ConfigStore(str(path))
            with patch("tabexplorer.persistence.protect_secret", return_value="encrypted-token"):
                self.assertTrue(store.save({"mcp": {"enabled": True, "token": "secret-token"}}))
            saved = json.loads(path.read_text(encoding="utf-8"))
            self.assertNotIn("token", saved["mcp"])
            self.assertEqual(saved["mcp"]["token_protected"], "encrypted-token")

            with patch("tabexplorer.persistence.unprotect_secret", return_value="secret-token"):
                loaded = ConfigStore(str(path)).load()
            self.assertEqual(loaded["mcp"]["token"], "secret-token")


if __name__ == "__main__":
    unittest.main()
