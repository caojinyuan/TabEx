import unittest
from unittest.mock import Mock, patch

from PyQt5.QtWidgets import QApplication, QMessageBox
from tabexplorer.chat import ChatWorker


class VioAgentChatTests(unittest.TestCase):
    def test_vio_agent_request_omits_system_messages(self):
        messages = [
            {"role": "system", "content": "local prompt"},
            {"role": "user", "content": "find a file"},
            {"role": "assistant", "content": "Which folder?"},
            {"role": "user", "content": "the current one"},
        ]
        response = Mock()
        response.iter_lines.return_value = [
            b'data: {"choices":[{"delta":{"content":"Found it."}}]}',
            b"data: [DONE]",
        ]
        session = Mock()
        session.post.return_value = response
        worker = ChatWorker(
            messages, "https://vio.example", "token", "MyAgent",
            stream=True, vio_agent_mode=True,
        )

        worker._request(session)

        payload = session.post.call_args.kwargs["json"]
        self.assertEqual(payload["model"], "MyAgent")
        self.assertEqual(payload["messages"], messages[1:])
        self.assertTrue(payload["stream"])
        self.assertEqual(messages[0]["role"], "system")

    def test_standard_chat_request_keeps_system_messages(self):
        messages = [{"role": "system", "content": "local prompt"},
                    {"role": "user", "content": "hello"}]
        response = Mock()
        response.iter_lines.return_value = [b"data: [DONE]"]
        session = Mock()
        session.post.return_value = response
        worker = ChatWorker(messages, "https://api.example", "token", "model", stream=True)

        worker._request(session)

        self.assertEqual(session.post.call_args.kwargs["json"]["messages"], messages)


class VioAgentSettingsTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        enabled = patch("tabexplorer.settings.ENABLE_AI_MCP", True)
        enabled.start()
        self.addCleanup(enabled.stop)

    def test_vio_preset_enables_server_agent_mode(self):
        from tabexplorer.settings import SettingsDialog

        dialog = SettingsDialog({"ai_chat": {"vio_agent_mode": False}})
        self.addCleanup(dialog.deleteLater)
        index = dialog.ai_preset_combo.findText("VIO Agent（服务器端 MCP）")
        self.assertGreaterEqual(index, 0)

        dialog.ai_preset_combo.setCurrentIndex(index)

        self.assertEqual(dialog.ai_api_url_edit.text(), "https://vio.automotive-wan.com:446")
        self.assertTrue(dialog.ai_vio_agent_mode_cb.isChecked())
        self.assertFalse(dialog.ai_system_prompt_edit.isEnabled())

    def test_retired_direct_vio_model_is_rejected(self):
        from tabexplorer.settings import SettingsDialog

        dialog = SettingsDialog({})
        self.addCleanup(dialog.deleteLater)
        dialog.ai_vio_agent_mode_cb.setChecked(True)
        dialog.ai_model_combo.setCurrentText("VIO:Claude 4.5 Sonnet")

        with patch.object(QMessageBox, "warning") as warning:
            dialog.accept()

        warning.assert_called_once()
        self.assertIs(dialog.settings_tabs.currentWidget(), dialog.ai_page)


if __name__ == "__main__":
    unittest.main()
