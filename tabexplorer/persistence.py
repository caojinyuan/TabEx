"""Configuration storage and session capture/restore ownership."""

import time
from . import search as _search
from .i18n import _set_app_language
from .debuglog import debug_print
from .search import apply_runtime_performance_config
from .json_store import JsonFileStore
from .theme import normalize_mode

_CRYPTPROTECT_UI_FORBIDDEN = 0x01


def protect_secret(text):
    """用 Windows DPAPI 加密（仅当前 Windows 用户可解密），返回 base64 文本；不可用时返回空串。"""
    try:
        import base64
        import win32crypt
        blob = win32crypt.CryptProtectData(text.encode('utf-8'), 'TabEx', None, None, None,
                                           _CRYPTPROTECT_UI_FORBIDDEN)
        return base64.b64encode(blob).decode('ascii')
    except Exception as error:
        debug_print(f"[Config] DPAPI protect failed: {error}")
        return ''


def unprotect_secret(token):
    """解密 protect_secret 的结果；失败（如配置来自其他用户或电脑）返回 None。"""
    try:
        import base64
        import win32crypt
        _description, data = win32crypt.CryptUnprotectData(base64.b64decode(token), None, None, None,
                                                           _CRYPTPROTECT_UI_FORBIDDEN)
        return data.decode('utf-8')
    except Exception as error:
        debug_print(f"[Config] DPAPI unprotect failed: {error}")
        return None


class ConfigStore(JsonFileStore):
    def __init__(self, path):
        super().__init__(path, dict)
        self.secret_unreadable = False
        # DPAPI 密文每次加密都不同；明文未变时复用上次密文，保持“内容未变不写盘”
        self._protected_key = ('', '')
        self._protected_mcp_token = ('', '')

    def _decrypt_api_key(self, config):
        ai = config.get("ai_chat")
        if not isinstance(ai, dict):
            return
        token = ai.pop("api_key_protected", "")
        if not isinstance(token, str) or not token:
            return
        plain = unprotect_secret(token)
        if plain is None:
            self.secret_unreadable = True
            ai["api_key"] = ""
            ai["api_key_protected"] = token
            return
        ai["api_key"] = plain
        self._protected_key = (plain, token)

    def _decrypt_mcp_token(self, config):
        mcp = config.get("mcp")
        if not isinstance(mcp, dict):
            return
        token = mcp.pop("token_protected", "")
        if not isinstance(token, str) or not token:
            return
        plain = unprotect_secret(token)
        if plain is None:
            self.secret_unreadable = True
            mcp["token"] = ""
            mcp["token_protected"] = token
            return
        mcp["token"] = plain
        self._protected_mcp_token = (plain, token)

    def _disk_view(self, config):
        """Return a disk-only copy with API credentials encrypted using Windows DPAPI."""
        disk_config = dict(config)
        secret_fields = (
            ("ai_chat", "api_key", "api_key_protected", "_protected_key"),
            ("mcp", "token", "token_protected", "_protected_mcp_token"),
        )
        for section_name, plain_name, protected_name, cache_name in secret_fields:
            section = config.get(section_name)
            if not isinstance(section, dict):
                continue
            plain = section.get(plain_name)
            protected = section.get(protected_name)
            if isinstance(plain, str) and plain:
                cached_plain, cached_token = getattr(self, cache_name)
                token = cached_token if cached_plain == plain and cached_token else protect_secret(plain)
                if not token:
                    raise ValueError(f'{plain_name} encryption failed; configuration was not saved')
                setattr(self, cache_name, (plain, token))
                disk_section = {key: value for key, value in section.items() if key != plain_name}
                disk_section[protected_name] = token
                disk_config[section_name] = disk_section
            elif isinstance(protected, str) and protected:
                disk_section = dict(section)
                disk_section.pop(plain_name, None)
                disk_config[section_name] = disk_section
        return disk_config

    @staticmethod
    def _merge_defaults(config, defaults):
        for key, default in defaults.items():
            value = config.get(key)
            if not isinstance(value, type(default)) or (isinstance(value, bool) and not isinstance(default, bool)):
                config[key] = default
            elif isinstance(default, dict):
                ConfigStore._merge_defaults(value, default)

    def load(self):
        """加载配置文件"""
        default_config = {
            "config_schema_version": 1,
            "enable_explorer_monitor": True,  # 默认启用Explorer监听
            "debug_mode": False,  # 默认关闭调试记录
            "explorer_monitor_debug": False,  # 默认关闭Explorer Monitor调试输出
            "file_op_max_workers": 0,  # 后台文件操作并发数：0=自动
            "file_op_speed_limit": 0,  # 复制/移动总限速（字节/秒）：0=不限
            "show_resource_usage_in_statusbar": False,  # 保留旧配置名，控制顶部 CPU/内存显示
            "enable_worktime": True,  # 工时记录功能总开关；关闭时隐藏入口并停止后台记录
            "pinned_tabs": [],  # 默认没有固定标签页
            "enable_cache_tabs": True,  # 默认启用缓存标签功能
            "cached_tabs": [],  # 缓存的非固定标签页
            "tab_session": {},  # 按面板和索引保存的完整布局；空值回退到旧布局
            "last_active_tab_path": "",  # 最近一次激活的标签页路径
            "split_session": {"active": False, "tabs": [], "active_index": 0},  # 右侧分屏组会话（用于重启/崩溃恢复分屏）
            "enable_tortoisegit_buttons": False,  # 默认关闭TortoiseGit按钮
            "preferred_terminal_tool": "cmd",  # 默认终端类型
            "enable_title_shortcuts": False,  # 按需启用应用启动区
            "pinned_title_tools": [],
            "title_shortcuts": [],  # 标题栏快捷方式（.lnk/.exe/.bat/.cmd/.ps1 路径）
            "enable_mouse_gestures": True,  # 默认启用鼠标手势（右键画线导航）
            "show_tab_group_markers": True,  # 默认显示标签分组颜色
            "multi_row_tabs": False,  # 默认使用单行标签栏
            "background_warmup": False,  # 默认关闭；开启后空闲时预热符合条件的未打开本地标签
            "tab_hibernate_minutes": 30,  # 后台标签闲置多久后释放 Shell 视图：0=关闭
            "screenshot_history_retention_days": 3,  # 截图历史保留天数：0=不自动删除
            "hotkey_bindings": {},  # 自定义按键 {命令: "Ctrl+T"}；未列出的命令使用默认按键
            "search_presets": [],  # 常用搜索条件（不含搜索路径）
            "auto_update_check": False,  # 默认关闭；开启后每天最多查询一次 GitHub 最新发布，只提示不下载
            "last_update_check": 0,
            "update_notified_version": "",
            # 快捷键配置
            "hotkeys": {
                "new_tab": True,           # Ctrl+T
                "close_tab": True,         # Ctrl+W
                "reopen_tab": True,        # Ctrl+Shift+T
                "switch_tab": True,        # Ctrl+Tab / Ctrl+Shift+Tab
                "switch_tab_number": True, # Ctrl+1..9
                "search": True,            # Ctrl+F
                "quick_find_current_dir": True,  # Ctrl+G
                "frequent_dirs": True,     # Ctrl+J - 常用目录跳转
                "navigate": True,          # Alt+Left/Right
                "go_up": True,             # Alt+Up
                "refresh": True,           # F5
                "add_bookmark": True,      # Ctrl+D
                "quick_copy": True,        # Alt+C - 快速复制选中项
                "quick_paste": True,       # Alt+V - 快速粘贴到当前目录
                "quick_delete": False,     # Alt+Delete - 强制删除（需显式启用）
                "cancel_file_op": True,    # Alt+Q - 取消后台复制/删除
                "copy_filename": True,     # Alt+Z - 复制选中文件名
                "copy_filepath": True,     # Alt+X - 复制文件路径\文件名
                "split_view": True,        # F3 - 左右分屏对比
                "insert_group_bookmark": True,  # F4 - 插入标签分组（保留旧键名兼容已有配置）
                "quick_open": True,        # Ctrl+P - 快速打开标签/书签/常用目录
                "color_theme": True,       # 选择颜色主题（默认未绑定按键）
                "screenshot": True         # Ctrl+Alt+Z - 屏幕截图（全局热键）
            },
            "language": "zh",              # 界面语言：zh / en
            "theme": "system",             # 主题：system（跟随 Windows）或 theme.THEME_MODES 中的颜色主题
            "recent_commands": [],         # 功能搜索中最近执行的命令（按使用顺序）
        }
        default_config["ai_chat"] = {
            "enabled": False,
            "api_url": "",       # OpenAI 兼容 API 基础地址，如 http://your-company/v1
            "api_key": "",       # API 密钥（可留空）
            "model": "gpt-3.5-turbo",
            "system_prompt": "",  # 留空则使用内置默认提示词
            "vio_agent_mode": False,  # VIO Agent 在服务端提供 system prompt 与 MCP 工具
            "panel_width": 360,  # 面板宽度（像素）
            "panel_visible": False,  # AI面板是否可见
            "allow_insecure_tls": False,  # 仅内网自签名服务：跳过 HTTPS 证书校验
        }
        default_config["mcp"] = {
            "enabled": False,
            "host": "127.0.0.1",
            "port": 8765,
            "token": "",
        }
        default_config["performance"] = {
            "content_search_chunk_size": _search.CONTENT_SEARCH_CHUNK_SIZE,
            "content_search_max_bytes_per_file": _search.CONTENT_SEARCH_MAX_BYTES_PER_FILE,
            "content_search_in_memory_threshold": _search.CONTENT_SEARCH_IN_MEMORY_THRESHOLD,
            "search_result_queue_maxsize": _search.SEARCH_RESULT_QUEUE_MAXSIZE,
            "search_result_batch_base": _search.SEARCH_RESULT_BATCH_BASE,
            "search_result_batch_min": _search.SEARCH_RESULT_BATCH_MIN,
            "search_result_batch_max": _search.SEARCH_RESULT_BATCH_MAX,
            "search_metadata_degrade_enabled": _search.SEARCH_METADATA_DEGRADE_ENABLED,
            "search_metadata_degrade_queue_ratio": _search.SEARCH_METADATA_DEGRADE_QUEUE_RATIO,
        }

        config = self.read(None)
        if config is None:
            apply_runtime_performance_config(default_config.get("performance"))
            return default_config
        if config.get("config_schema_version") != 1 and not config.get("title_shortcuts"):
            config["enable_title_shortcuts"] = False
        if config.get("config_schema_version") != 1 and isinstance(config.get("hotkeys"), dict):
            config["hotkeys"]["quick_delete"] = False
        self._merge_defaults(config, default_config)
        config.pop("show_bottom_statusbar", None)
        config.pop("auto_check_updates", None)
        config.pop("resource_snapshot_logging", None)
        config.pop("resource_snapshot_interval_ms", None)
        config["theme"] = normalize_mode(config.get("theme"))
        self._decrypt_api_key(config)
        self._decrypt_mcp_token(config)
        apply_runtime_performance_config(config.get("performance"))
        _set_app_language(config.get("language", "zh"))
        return config

    def save(self, config):
        """实际写入config.json（原子写入：先写临时文件再重命名；内容无变化时跳过写盘）"""
        if not isinstance(config, dict):
            return self.report_error('Invalid JSON data structure')
        if self.write_blocked:
            return self.report_error(self.last_error)
        try:
            return super().save(self._disk_view(config))
        except (TypeError, ValueError) as error:
            return self.report_error(error)


class SessionController:
    def __init__(self, window):
        self.window = window

    def _capture_named_workspace(self):
        window = self.window
        groups = []
        active_group = 0
        for tab_widget, content_stack in window._all_groups():
            tabs = []
            selected = 0
            for index in range(content_stack.count()):
                tab = content_stack.widget(index)
                if not getattr(tab, 'current_path', ''):
                    continue
                if index == tab_widget.currentIndex():
                    selected = len(tabs)
                if tab is getattr(window, '_active_pane', None):
                    active_group = len(groups)
                tabs.append({
                    'path': tab.current_path,
                    'is_shell': tab.current_path.startswith('shell:'),
                    'is_pinned': bool(getattr(tab, 'is_pinned', False)),
                    'bookmark_group_color': str(getattr(tab, 'bookmark_group_color', '') or ''),
                    'tab_group_separator_after': bool(getattr(tab, 'tab_group_separator_after', False)),
                    'tab_group_separator_color': str(getattr(tab, 'tab_group_separator_color', '') or ''),
                    'tab_group_separator_name': str(getattr(tab, 'tab_group_separator_name', '') or ''),
                    'tab_group_name': str(getattr(tab, 'tab_group_name', '') or ''),
                    'tab_group_collapsed': bool(getattr(tab, 'tab_group_collapsed', False)),
                })
            if tabs:
                groups.append({'tabs': tabs, 'active_index': selected})
        return {'version': 1, 'groups': groups, 'active_group': active_group}

    @staticmethod
    def valid_workspace(state):
        if not isinstance(state, dict) or state.get('version', 1) != 1:
            return False
        groups = state.get('groups')
        return (isinstance(groups, list) and 1 <= len(groups) <= 2
                and all(isinstance(g, dict) and isinstance(g.get('tabs'), list)
                        and isinstance(g.get('active_index', 0), int)
                        and all(isinstance(t, dict) and isinstance(t.get('path'), str) and t['path'].strip()
                                for t in g['tabs']) for g in groups)
                and any(g['tabs'] for g in groups))

    def _get_pinned_paths_from_config(self):
        """兼容 pinned_tabs 的新旧格式，统一提取路径列表。"""
        window = self.window
        paths = []
        for entry in window.config.get("pinned_tabs", []) or []:
            if isinstance(entry, dict):
                p = entry.get('path', '')
            else:
                p = entry
            if p:
                paths.append(p)
        return paths

    @staticmethod
    def _legacy_pane(groups, index):
        tabs, selected = [], 0
        if index < len(groups):
            group = groups[index]
            for i, tab in enumerate(group['tabs']):
                if not tab['is_pinned']:
                    if i == group['active_index']:
                        selected = len(tabs)
                    tabs.append({k: v for k, v in tab.items() if k != 'is_pinned'})
        return {'active': bool(tabs), 'tabs': tabs, 'active_index': selected}

    def _get_last_active_tab_path(self):
        window = self.window
        try:
            current_tab = window.get_current_tab_widget()
            current_path = getattr(current_tab, 'current_path', '') if current_tab else ''
            return current_path or ""
        except Exception:
            return ""

    def _restore_last_active_tab(self):
        window = self.window
        last_active_path = window.config.get("last_active_tab_path", "")
        if not last_active_path:
            return False

        tab_index = window.find_tab_index_by_path(last_active_path)
        if tab_index < 0:
            return False

        window.tab_widget.setCurrentIndex(tab_index)
        return True

    def _restore_split_session(self):
        """根据持久化的 split_session 恢复右侧分屏组（启动/崩溃恢复时调用）。

        左侧组至少要有一个标签，右侧分屏才独立成立。返回 True 表示已恢复分屏。"""
        window = self.window
        if not window.config.get("enable_cache_tabs", True):
            return False
        state = window.config.get("split_session", {}) or {}
        if not state.get("active"):
            return False
        tabs = state.get("tabs", []) or []
        if not tabs:
            return False
        # 左侧主组必须至少保留一个标签，否则不进入分屏
        if not hasattr(window, 'tab_widget') or window.tab_widget.count() == 0:
            return False
        # 显示右侧分屏 UI 布局，然后逐个在右侧组创建标签
        window._activate_split_layout()
        added = 0
        for tab_info in tabs:
            path = tab_info.get('path', '')
            if not path:
                continue
            try:
                window.add_new_tab(
                    path,
                    is_shell=tab_info.get('is_shell', False),
                    target_tabwidget=window.split_tab_widget,
                    activate=False,
                    bookmark_group_color=(
                        tab_info.get('bookmark_group_color', '')
                        or tab_info.get('tab_group_separator_color', '')
                    ),
                    tab_group_separator_after=tab_info.get('tab_group_separator_after', False),
                    tab_group_separator_color=tab_info.get('tab_group_separator_color', ''),
                    tab_group_separator_name=tab_info.get('tab_group_separator_name', ''),
                    tab_group_name=tab_info.get('tab_group_name', ''),
                    tab_group_collapsed=bool(tab_info.get('tab_group_collapsed', False)),
                )
                added += 1
            except Exception as e:
                debug_print(f"[App] 恢复右侧分屏标签失败: {path} -> {e}")
        if added == 0:
            # 一个都没成功 → 收起分屏，回到单组
            window._teardown_split_group()
            return False
        active_index = state.get("active_index", 0)
        if 0 <= active_index < window.split_tab_widget.count():
            window.split_tab_widget.setCurrentIndex(active_index)
        return True

    def save_session_snapshot(self, immediate=False):
        window = self.window
        if not hasattr(window, 'config') or not hasattr(window, 'tab_widget'):
            return
        if getattr(window, '_startup_session_pending', False) or getattr(window, '_restoring_tab_batch', False):
            return

        try:
            import time
            window._last_snapshot_save_time_ms = int(time.monotonic() * 1000)
            session = self._capture_named_workspace() if window.config.get("enable_cache_tabs", True) else {}

            new_active = window._get_last_active_tab_path()

            # 快照内容无变化时跳过写盘，避免无意义IO和日志刷屏
            # 使用 JSON 签名比较，避免 list/dict 对象引用差异导致误判
            import json as _json
            _sig = _json.dumps(session, sort_keys=True, ensure_ascii=False) + '|' + new_active
            # immediate=True 用于关闭/初始化等关键时机，必须确保落盘，因此绕过签名去重
            if not immediate and _sig == getattr(window, '_last_snapshot_sig', ''):
                return
            window._last_snapshot_sig = _sig

            groups = session.get('groups', [])
            cached_tabs = self._legacy_pane(groups, 0)['tabs']
            split_session = self._legacy_pane(groups, 1)
            window.config["tab_session"] = session
            window.config["cached_tabs"] = cached_tabs  # projection for older versions
            window.config["last_active_tab_path"] = new_active
            window.config["split_session"] = split_session
            window.save_config(immediate=immediate)
            debug_print(
                f"[App] 会话快照已更新: tabs={len(cached_tabs)}, active='{new_active}', "
                f"split={'on' if split_session.get('active') else 'off'}({len(split_session.get('tabs', []))})"
            )
        except Exception as e:
            debug_print(f"Error saving session snapshot: {e}")
