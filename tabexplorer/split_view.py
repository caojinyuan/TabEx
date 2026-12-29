"""左右分屏：进入/退出分屏、单侧地址栏停靠与书签栏位置同步。

由 MainWindow 继承；从 mainwindow.py 拆出，行为不变。"""

from PyQt5.QtWidgets import QWidget

from ._mainwindow_ref import mainwindow_module as _mw
from .hotkeys import _hotkey_text
from .i18n import tr


class SplitViewMixin:
    def toggle_split_view(self):
        """切换左右分屏：把当前标签移动到右侧标签组；再次触发则把右侧标签移回左侧并关闭分屏。

        与“复制视图”不同，这里移动的是真实标签内容（含其嵌入的资源管理器、历史与状态），
        右侧拥有自己的标签栏（位于书签栏上方，与左侧并排），并支持双击空白处新建标签、
        关闭、拖拽等原生功能。左右两侧均为完整可交互标签组，快捷键/手势作用于最近点击的面板。"""
        if getattr(self, '_split_active', False):
            self._merge_split_back()
            _mw.show_toast(self, tr("分屏对比"), tr("已将右侧标签合并回左侧。"), level="info", duration=1500)
        else:
            self._enter_split_view()

    def _on_split_tab_changed(self, index):
        """右侧标签组当前项变化：同步右侧内容栈，仅当前标签保持刷新，其余暂停以避免卡顿。"""
        scs = getattr(self, 'split_content_stack', None)
        if scs is None:
            return
        if 0 <= index < scs.count():
            scs.setCurrentIndex(index)
        # 拖拽重排期间仅同步显示，跳过重型刷新切换（与左侧 on_tab_changed 一致）
        if getattr(self, '_tab_drag_in_progress', False):
            return
        self._reveal_hidden_current_tab(getattr(self, 'split_tab_widget', None), index)
        # 仅右侧当前可见标签保持高频刷新；其余右侧后台标签暂停轮询，
        # 避免多次切换后累积多个活跃面板导致 COM/scandir 高频轮询卡顿
        for i in range(scs.count()):
            tab_item = scs.widget(i)
            if tab_item and hasattr(tab_item, 'set_refresh_active'):
                try:
                    tab_item.set_refresh_active(i == index)
                except Exception:
                    pass
        content = scs.widget(index) if 0 <= index < scs.count() else None
        if content is not None:
            self._active_pane = content
        try:
            self.update_navigation_buttons()
        except Exception:
            pass

    def _get_split_pane(self):
        """返回右侧分屏标签组当前显示的面板（FileExplorerTab），未分屏返回 None。"""
        if not getattr(self, '_split_active', False):
            return None
        stw = getattr(self, 'split_tab_widget', None)
        scs = getattr(self, 'split_content_stack', None)
        if stw is None or scs is None or stw.count() == 0:
            return None
        idx = stw.currentIndex()
        if 0 <= idx < scs.count():
            return scs.widget(idx)
        return None

    def _sync_split_tabbar_width(self):
        """分屏模式下左右标签栏已分别内嵌于各自面板顶部，随分割器自动对齐。"""
        return

    def _undock_single_pathbar(self, only_tab=None):
        """将当前停靠在单屏顶部地址槽中的 path_bar 归还其所属标签页。"""
        from PyQt5 import sip
        docked_tab = getattr(self, '_docked_pathbar_tab', None)
        docked_bar = getattr(self, '_docked_pathbar_widget', None)
        if docked_tab is None and docked_bar is None:
            return
        if only_tab is not None and docked_tab is not only_tab:
            return
        self._docked_pathbar_tab = None
        self._docked_pathbar_widget = None
        slot_layout = getattr(self, '_single_pathbar_layout', None)
        if docked_bar is not None and not sip.isdeleted(docked_bar):
            if slot_layout is not None:
                try:
                    slot_layout.removeWidget(docked_bar)
                except RuntimeError:
                    pass
            if docked_tab is not None and not sip.isdeleted(docked_tab):
                tab_layout = docked_tab.layout()
                if tab_layout is not None:
                    tab_layout.insertWidget(0, docked_bar)
                else:
                    docked_bar.setParent(docked_tab)
                docked_bar.show()

    def _sync_single_pane_pathbar(self, *_args):
        """单屏 Chrome 模式下把当前活动标签的 path_bar 无缝停靠在标签栏正下方、书签栏正上方；分屏时归还各自面板。"""
        from PyQt5 import sip
        slot = getattr(self, '_single_pathbar_slot', None)
        slot_layout = getattr(self, '_single_pathbar_layout', None)
        if slot is None or slot_layout is None:
            return
        search = getattr(self, 'search_button', None)
        if getattr(self, '_split_active', False):
            self._undock_single_pathbar()
            slot.setVisible(False)
            if search is not None:
                search.show()
            return
        cs = getattr(self, 'content_stack', None)
        tab = cs.currentWidget() if cs is not None else None
        bar = getattr(tab, 'path_bar', None)
        has_address = isinstance(bar, QWidget) and not sip.isdeleted(bar)
        if search is not None:
            search.setVisible(not has_address)
        if (tab is getattr(self, '_docked_pathbar_tab', None)
                and bar is getattr(self, '_docked_pathbar_widget', None)
                and isinstance(bar, QWidget) and not sip.isdeleted(bar)):
            slot.setVisible(True)
            return
        self._undock_single_pathbar()
        if isinstance(bar, QWidget) and not sip.isdeleted(bar):
            tab_layout = tab.layout() if tab is not None else None
            if tab_layout is not None:
                tab_layout.removeWidget(bar)
            slot_layout.insertWidget(0, bar, 1)
            bar.show()
            h = bar.height() or bar.sizeHint().height()
            if h > 0:
                slot.setFixedHeight(h)
            slot.setVisible(True)
            self._docked_pathbar_tab = tab
            self._docked_pathbar_widget = bar
        else:
            slot.setVisible(False)

    def toggle_bookmark_bar(self, visible):
        self.config['show_bookmark_bar'] = bool(visible)
        self._sync_bookmark_bar_placement()
        self.save_config()

    def _sync_bookmark_bar_placement(self):
        """单屏时书签栏位于地址栏下方（Chrome 秩序）；分屏时移至全局顶部，让左右面板各自保持「标签↔地址→文件」纯净工作台。"""
        menu_bar = getattr(self, 'menu_bar', None)
        single_slot = getattr(self, '_single_bookmark_slot', None)
        single_layout = getattr(self, '_single_bookmark_layout', None)
        global_slot = getattr(self, '_global_bookmark_slot', None)
        global_layout = getattr(self, '_global_bookmark_layout', None)
        if menu_bar is None or single_slot is None or global_slot is None:
            return
        visible = self.config.get('show_bookmark_bar', True)
        if getattr(self, '_split_active', False):
            single_layout.removeWidget(menu_bar)
            global_layout.addWidget(menu_bar)
            menu_bar.setVisible(visible)
            single_slot.setVisible(False)
            global_slot.setVisible(visible)
        else:
            global_layout.removeWidget(menu_bar)
            single_layout.addWidget(menu_bar)
            menu_bar.setVisible(visible)
            global_slot.setVisible(False)
            single_slot.setVisible(visible)

    def _activate_split_layout(self):
        """显示右侧分屏组的 UI 布局（加入分割器、切换全局书签栏、设置尺寸与折叠属性）。

        供“进入分屏”与“启动/崩溃恢复”共用，只负责布局，不涉及具体标签内容。"""
        self._split_active = True
        self._sync_single_pane_pathbar()
        self._sync_bookmark_bar_placement()
        right_pane = getattr(self, '_right_pane_widget', self.split_content_stack)
        if self.splitter.indexOf(right_pane) < 0:
            self.splitter.insertWidget(1, right_pane)
        right_pane.setVisible(True)
        self.split_content_stack.setVisible(True)
        self.split_tab_widget.setVisible(True)
        self._update_tab_bar_height()
        # 分屏后：左侧面板(0)、右侧面板(1) 不可折叠，AI 面板(2) 可折叠（如果存在）
        try:
            self.splitter.setCollapsible(0, False)
            self.splitter.setCollapsible(1, False)
            if self.chat_panel is not None and self.splitter.count() > 2:
                self.splitter.setCollapsible(2, True)
        except Exception:
            pass
        # 左右各半，保留 AI 面板宽度
        try:
            chat_w = self.chat_panel.width() if (self.chat_panel is not None and self.chat_panel.isVisible()) else 0
            total = max(self.splitter.width() - chat_w, 200)
            half = max(total // 2, 100)
            if self.chat_panel is not None:
                self.splitter.setSizes([half, half, chat_w])
            else:
                self.splitter.setSizes([half, half])
        except Exception:
            pass
        if hasattr(self, 'split_view_btn'):
            self.split_view_btn.setChecked(True)
        self._refresh_context_actions()

    def _enter_split_view(self):
        """把当前标签从左侧标签组移动到右侧标签组（含其嵌入内容、历史与状态）。"""
        cur = self.tab_widget.currentIndex()
        if cur < 0:
            return
        content = self.content_stack.widget(cur)
        if content is None:
            return
        title = self.tab_widget.tabText(cur)
        # 仅有一个标签时，先在左侧补一个默认标签，避免移走后左侧空白
        if self.tab_widget.count() < 2:
            self.add_new_tab()
            if self.tab_widget.count() < 2:
                _mw.show_toast(self, tr("分屏失败"), tr("无法创建用于左侧的新标签页。"), level="warning", duration=2500)
                return
        # 重新计算被移动标签的当前索引（content_stack 与 tab_widget 索引保持一致）
        idx = self.content_stack.indexOf(content)
        if idx < 0:
            return
        # 先归还单屏停靠的地址栏，再从左侧分离（先 content_stack 再 tab_widget，保持索引同步）
        self._undock_single_pathbar(content)
        self.content_stack.removeWidget(content)
        _mw._remove_tab_and_page(self.tab_widget, idx)
        # 显示右侧分屏 UI 布局（加入分割器并设置尺寸）
        self._activate_split_layout()
        # 放入右侧标签组（占位标签 + 实际内容，索引保持同步）
        self.split_content_stack.addWidget(content)
        new_idx = self.split_tab_widget.addTab(QWidget(), title)
        self.split_tab_widget.setCurrentIndex(new_idx)
        try:
            content.set_refresh_active(True)
        except Exception:
            pass
        self._active_pane = content
        # 持久化分屏状态，确保重启/崩溃后可恢复
        self._schedule_session_snapshot()
        key = _hotkey_text(self.config, 'split_view')
        _mw.show_toast(self, tr("分屏对比"), tr("已将当前标签移到右侧。再次按 {} 合并回左侧。").format(key) if key
                   else tr("已将当前标签移到右侧。"), level="info", duration=2000)

    def _merge_split_back(self):
        """把右侧标签组中的标签全部移回左侧标签组并关闭分屏（静默，供关闭流程复用）。"""
        stw = getattr(self, 'split_tab_widget', None)
        scs = getattr(self, 'split_content_stack', None)
        if stw is None or scs is None:
            self._teardown_split_group()
            return
        last_idx = -1
        while stw.count() > 0:
            content = scs.widget(0)
            title = stw.tabText(0)
            _mw._remove_tab_and_page(stw, 0)
            if content is None:
                continue
            scs.removeWidget(content)
            self.content_stack.addWidget(content)
            last_idx = self.tab_widget.addTab(QWidget(), title)
        if last_idx >= 0:
            self.tab_widget.setCurrentIndex(last_idx)
        self._teardown_split_group()
        # 合并回左侧后持久化，清除已保存的分屏状态
        self._schedule_session_snapshot()

    def _teardown_split_group(self):
        """收起右侧标签组：隐藏右侧独立面板，恢复单屏 Chrome 布局（标签↔地址→书签→文件）。"""
        self._split_active = False
        self._update_tab_bar_height()
        if getattr(self, '_sync_browse', False):
            self._set_sync_browse(False)
        stw = getattr(self, 'split_tab_widget', None)
        scs = getattr(self, 'split_content_stack', None)
        right_pane = getattr(self, '_right_pane_widget', None)
        if stw is not None:
            stw.setVisible(False)
            stw.setMinimumWidth(0)
            stw.setMaximumWidth(16777215)
        if scs is not None:
            scs.setVisible(False)
        if right_pane is not None:
            right_pane.setVisible(False)
            try:
                right_pane.setParent(None)  # 从分割器移除，恢复 [left_pane, chat_panel] 布局
            except Exception:
                pass
        elif scs is not None:
            try:
                scs.setParent(None)
            except Exception:
                pass
        self._sync_bookmark_bar_placement()
        self._sync_single_pane_pathbar()
        self._active_pane = None
        # 恢复 splitter 折叠属性：左侧面板(0) 不可折叠，AI 面板(1) 可折叠
        self._update_active_pane_indicator()
        try:
            self.splitter.setCollapsible(0, False)
            if self.splitter.count() > 1:
                self.splitter.setCollapsible(1, True)
        except Exception:
            pass
        try:
            chat_w = self.chat_panel.width() if (self.chat_panel is not None and self.chat_panel.isVisible()) else 0
            total = max(self.splitter.width() - chat_w, 200)
            self.splitter.setSizes([total, chat_w])
        except Exception:
            pass
        if hasattr(self, 'split_view_btn'):
            self.split_view_btn.setChecked(False)
