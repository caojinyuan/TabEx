"""主窗口的 AI 助手 / MCP 服务逻辑。

功能默认隐藏（TabEx.py 中 ENABLE_AI_MCP = False）。关闭时本模块不会导入 chat、mcp_server，
也不会创建面板或监听端口；完善后把开关改为 True 即可恢复入口。
"""

from .constants import ENABLE_AI_MCP
from .debuglog import debug_print
from .i18n import tr
from .widgets import show_toast


class AssistantMixin:
    chat_panel = None
    _mcp_http_service = None
    _mcp_server_signature = None
    _mcp_ui_bridge = None

    def _ensure_chat_panel_created(self):
        """确保聊天面板已创建（延迟创建）。"""
        if self.chat_panel is not None:
            return
        from .chat import ChatPanel
        self.chat_panel = ChatPanel(self)
        ai_panel_width = int(self.config.get("ai_chat", {}).get("panel_width", 360) * self.dpi_scale)
        self.chat_panel.setMinimumWidth(260)
        self.chat_panel.setFixedWidth(ai_panel_width)
        self.chat_panel.setVisible(False)
        if getattr(self, '_split_active', False):
            self.splitter.insertWidget(2, self.chat_panel)
            self.splitter.setCollapsible(2, True)
        else:
            self.splitter.addWidget(self.chat_panel)
            self.splitter.setCollapsible(1, True)

    def toggle_chat_panel(self):
        """切换 AI 聊天面板的显示/隐藏。"""
        if not ENABLE_AI_MCP:
            debug_print("[AI] Assistant is disabled by ENABLE_AI_MCP")
            return
        self._ensure_chat_panel_created()
        visible = not self.chat_panel.isVisible()
        self.chat_panel.setVisible(visible)
        if hasattr(self, 'ai_chat_btn'):
            self.ai_chat_btn.setChecked(visible)
        if "ai_chat" not in self.config:
            self.config["ai_chat"] = {}
        self.config["ai_chat"]["panel_visible"] = visible
        self.save_config()
        if visible:
            ai_panel_width = int(self.config.get("ai_chat", {}).get("panel_width", 360) * self.dpi_scale)
            sizes = self.splitter.sizes()
            total = sum(sizes)
            self.splitter.setSizes([total - ai_panel_width, ai_panel_width])
            self.update_chat_context()
            self.chat_panel.input_box.setFocus()

    def send_prompt_to_ai(self, prompt: str) -> bool:
        """确保 AI 面板可见并发送一条预置提示词。"""
        cfg = self.config.get("ai_chat", {})
        if not ENABLE_AI_MCP or not cfg.get("enabled", False):
            show_toast(self, tr("提示"), tr("AI 助手未启用，请先在设置中开启"), level="warning")
            return False
        self._ensure_chat_panel_created()
        if not self.chat_panel.isVisible():
            self.toggle_chat_panel()
        self.update_chat_context()
        try:
            return bool(self.chat_panel.submit_external_prompt(prompt))
        except Exception as e:
            show_toast(self, tr("错误"), tr("❌ 请求失败: {}").format(e), level="error")
            return False

    def update_chat_context(self):
        """将当前标签页路径同步到 AI 聊天面板的上下文提示。"""
        if self.chat_panel is None or not self.chat_panel.isVisible():
            return
        try:
            tab = self.get_current_tab_widget()
            if tab and hasattr(tab, 'current_path'):
                self.chat_panel.update_context(tab.current_path or "")
        except Exception:
            pass

    def apply_mcp_server_config(self):
        config = self.config.get("mcp", {})
        enabled = ENABLE_AI_MCP and bool(config.get("enabled", False))
        signature = (
            config.get("host", "127.0.0.1"),
            config.get("port", 8765),
            config.get("token", ""),
        )
        if not enabled:
            self._stop_mcp_server()
            return
        if self._mcp_http_service is not None and signature == self._mcp_server_signature:
            return
        self._stop_mcp_server()
        try:
            from .mcp_server import McpHttpService, McpToolService, McpUiBridge
            if self._mcp_ui_bridge is None:
                self._mcp_ui_bridge = McpUiBridge(self)
            service = McpHttpService(
                signature[0], signature[1], signature[2],
                McpToolService(self._mcp_ui_bridge.get_context),
            )
            service.start()
        except (OSError, ValueError) as error:
            debug_print(f"[MCP] Server start failed: {error}")
            show_toast(self, tr("MCP 服务启动失败"), str(error), level="error")
            return
        self._mcp_http_service = service
        self._mcp_server_signature = signature
        debug_print(f"[MCP] Server listening at http://{signature[0]}:{service.address[1]}/mcp")

    def _stop_mcp_server(self):
        service = getattr(self, "_mcp_http_service", None)
        self._mcp_http_service = None
        self._mcp_server_signature = None
        if service is not None:
            service.stop()
            debug_print("[MCP] Server stopped")
