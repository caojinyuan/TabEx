"""Shell COM operations, called only on the browser's owning apartment."""

import ctypes
import ctypes.wintypes
import os
import time
from dataclasses import dataclass

import pywintypes

from .debuglog import debug_print


_IID_SHELL_VIEW = None


@dataclass
class ViewState:
    count: int
    selected: list
    focused: list | None
    bottom: list | None


def _folder_view(browser):
    import pythoncom
    from comtypes import COMError, GUID
    from win32com.shell import shell

    try:
        raw = browser.GetCurrentView(ctypes.byref(GUID(str(shell.IID_IFolderView))))
    except COMError as error:
        raise OSError(str(error)) from error
    if not raw:
        raise OSError('No active folder view')
    try:
        return pythoncom.ObjectFromAddress(raw, shell.IID_IFolderView)
    finally:
        # ObjectFromAddress adds a reference; release the one returned by GetCurrentView.
        methods = ctypes.cast(raw, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p))).contents
        ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)(methods[2])(raw)


def _bottom_visible_index(hwnd, count):
    import win32con
    import win32gui

    indices = []

    def inspect(child, _):
        kind = win32gui.GetClassName(child)
        if kind == 'ScrollBar' and win32gui.GetWindowLong(child, win32con.GWL_STYLE) & win32con.SBS_VERT:
            # DirectUI exposes a scaled scrollbar rather than a list-view row number.
            _, low, high, page, pos, _ = win32gui.GetScrollInfo(child, win32con.SB_CTL)
            if pos > low and page:
                indices.append((pos - low + page) * count // (high - low + 1))
        elif kind == 'SysListView32':
            first = win32gui.SendMessage(child, 0x1027, 0, 0)  # LVM_GETTOPINDEX
            if first > 0:
                indices.append(first + win32gui.SendMessage(child, 0x1028, 0, 0) - 1)

    win32gui.EnumChildWindows(hwnd, inspect, None)
    return min(indices[0], count - 1) if indices else None


def capture_view_state(browser):
    """Copy relative Shell identifiers, not row numbers or live COM interfaces."""
    if not browser:
        return None
    import pythoncom
    import win32clipboard
    from win32com.shell import shell
    try:
        folder = _folder_view(browser)
        view = folder.QueryInterface(shell.IID_IShellView)
        count = folder.ItemCount(2)
        if not count:
            return None
        selected = []
        if folder.ItemCount(1):
            data = view.GetItemObject(1, pythoncom.IID_IDataObject)
            format_id = win32clipboard.RegisterClipboardFormat('Shell IDList Array')
            medium = data.GetData((format_id, None, pythoncom.DVASPECT_CONTENT, -1, pythoncom.TYMED_HGLOBAL))
            _, selected = shell.StringAsCIDA(medium.data)
        focused = folder.GetFocusedItem()
        bottom = _bottom_visible_index(view.GetWindow(), count)
        return ViewState(count, selected, [folder.Item(focused)] if focused is not None and focused >= 0 else None,
                         [folder.Item(bottom)] if bottom is not None else None)
    except (OSError, pywintypes.com_error, pywintypes.error, ValueError) as error:
        debug_print(f'[Shell view] Cannot capture view state: {error}')
        return None


def preview_view_item(browser, name):
    if not browser:
        return False
    from win32com.shell import shell
    try:
        folder = _folder_view(browser)
        _, pidl, _ = folder.GetFolder(shell.IID_IShellFolder).ParseDisplayName(0, None, name)
        folder.QueryInterface(shell.IID_IShellView).SelectItem(pidl, 0x40000000 | 1 | 4 | 8 | 16)
        return True
    except (OSError, pywintypes.com_error, ValueError) as error:
        debug_print(f'[Quick Find] Cannot preview item: {error}')
        return False


def restore_view_state(browser, state, *, waking=False, wait_for_items=False):
    """Return False while the new Shell view is still being populated."""
    if not browser:
        return False
    from win32com.shell import shell
    no_focus = 0x40000000  # SVSI_NOTAKEFOCUS: never steal keyboard focus from a popup or another pane.
    try:
        folder = _folder_view(browser)
        count = folder.ItemCount(2)
        if not count or (wait_for_items and count < state.count):
            return False
        view = folder.QueryInterface(shell.IID_IShellView)
        if waking and (folder.ItemCount(1) or _bottom_visible_index(view.GetWindow(), count) is not None):
            return True
        folder.SelectItem(0, no_focus | 4 | 8)
        for item, flags in ((state.bottom, 8), (state.focused, 16)):
            if item:
                try:
                    view.SelectItem(item, no_focus | flags)
                except pywintypes.com_error as error:
                    debug_print(f'[Shell view] Anchor no longer available: {error}')
        for item in state.selected:
            try:
                view.SelectItem(item, no_focus | 1)
            except pywintypes.com_error as error:
                debug_print(f'[Shell view] Selection no longer available: {error}')
        return True
    except (OSError, pywintypes.com_error, pywintypes.error, ValueError) as error:
        debug_print(f'[Shell view] Cannot restore view state: {error}')
        return False


def translate_ieb_accelerator(browser, message):
    global _IID_SHELL_VIEW
    try:
        if _IID_SHELL_VIEW is None:
            from comtypes import GUID
            _IID_SHELL_VIEW = GUID("{000214E3-0000-0000-C000-000000000046}")
        result = browser.GetCurrentView(ctypes.byref(_IID_SHELL_VIEW))
        ptr = int(result) if result else 0
        if not ptr:
            return False
        size = ctypes.sizeof(ctypes.c_void_p)
        vtable = ctypes.c_void_p.from_address(ptr).value
        try:
            address = ctypes.c_void_p.from_address(vtable + 5 * size).value
            translate = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.c_void_p)(address)
            native_msg = ctypes.wintypes.MSG()
            native_msg.hWnd = message.hwnd
            native_msg.message = message.message
            native_msg.wParam = message.wParam
            native_msg.lParam = message.lParam
            native_msg.time = message.time
            native_msg.pt.x = message.pt_x
            native_msg.pt.y = message.pt_y
            return translate(ptr, ctypes.byref(native_msg)) == 0
        finally:
            address = ctypes.c_void_p.from_address(vtable + 2 * size).value
            ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)(address)(ptr)
    except Exception as error:
        debug_print(f"[IEB KeyFilter] TranslateAccelerator failed: {error}")
        return False


def browse_ieb_pidl(browser, pidl):
    debug_print("[Performance] BrowseToIDList started")
    started = time.monotonic()
    browser.BrowseToIDList(pidl, 0)
    debug_print(f"[Performance] BrowseToIDList took {(time.monotonic() - started) * 1000:.0f}ms")


def set_ieb_current_view_mode(browser, view_mode):
    """通过 IFolderView::SetCurrentViewMode 设置 IExplorerBrowser 视图模式。

    返回 True 表示已设置，'unchanged' 表示已是目标模式（未调用 Set），False 表示失败。"""
    try:
        if not browser:
            return False

        from comtypes import GUID as _GUID
        iid_sv = _GUID("{000214E3-0000-0000-C000-000000000046}")
        ppv_sv = browser.GetCurrentView(ctypes.byref(iid_sv))
        sv_ptr = int(ppv_sv) if ppv_sv else 0
        if not sv_ptr:
            return False

        _vp_size = ctypes.sizeof(ctypes.c_void_p)
        try:
            # QI(IShellView -> IFolderView)
            iid_fv = _GUID("{CDE725B0-CCC9-4519-917E-325D72FAB4CE}")
            vtable_ptr = ctypes.c_void_p.from_address(sv_ptr).value
            qi_addr = ctypes.c_void_p.from_address(vtable_ptr).value
            _QI = ctypes.WINFUNCTYPE(
                ctypes.c_long,
                ctypes.c_void_p,
                ctypes.POINTER(type(iid_fv)),
                ctypes.POINTER(ctypes.c_void_p),
            )
            qi_fn = _QI(qi_addr)

            fv_ptr = ctypes.c_void_p(0)
            hr_qi = qi_fn(sv_ptr, ctypes.byref(iid_fv), ctypes.byref(fv_ptr))
            if hr_qi != 0 or not fv_ptr.value:
                return False

            try:
                # IFolderView vtable: QI(0), AddRef(1), Release(2),
                # GetCurrentViewMode(3), SetCurrentViewMode(4)
                fv_vtbl = ctypes.c_void_p.from_address(fv_ptr.value).value
                get_mode_addr = ctypes.c_void_p.from_address(fv_vtbl + 3 * _vp_size).value
                _GET_VIEW_MODE = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p,
                                                    ctypes.POINTER(ctypes.c_uint))
                current_mode = ctypes.c_uint(0)
                if (_GET_VIEW_MODE(get_mode_addr)(fv_ptr.value, ctypes.byref(current_mode)) == 0
                        and current_mode.value == int(view_mode)):
                    return 'unchanged'
                set_mode_addr = ctypes.c_void_p.from_address(fv_vtbl + 4 * _vp_size).value
                _SET_VIEW_MODE = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.c_uint)
                hr_set = _SET_VIEW_MODE(set_mode_addr)(fv_ptr.value, int(view_mode))
                return hr_set == 0
            finally:
                rel_addr = ctypes.c_void_p.from_address(fv_vtbl + 2 * _vp_size).value
                _REL = ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)
                _REL(rel_addr)(fv_ptr.value)
        finally:
            sv_vtbl = ctypes.c_void_p.from_address(sv_ptr).value
            rel_addr = ctypes.c_void_p.from_address(sv_vtbl + 2 * _vp_size).value
            _REL = ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)
            _REL(rel_addr)(sv_ptr)
    except Exception as e:
        debug_print(f"[ViewMode] _set_ieb_current_view_mode error: {e}")
        return False


def get_ieb_selection_count(browser):
    """通过 IFolderView COM 接口获取 IExplorerBrowser 的选中项数量。
    先获取 IShellView（已验证可用），再 QueryInterface 获取 IFolderView。"""
    try:
        from comtypes import GUID as _GUID
        # 先获取 IShellView（已验证此路径可靠工作）
        iid_sv = _GUID("{000214E3-0000-0000-C000-000000000046}")
        ppv_sv = browser.GetCurrentView(ctypes.byref(iid_sv))
        sv_ptr = int(ppv_sv) if ppv_sv else 0
        if not sv_ptr:
            return None
        try:
            _vp_size = ctypes.sizeof(ctypes.c_void_p)
            # 通过 IShellView 的 QueryInterface 获取 IFolderView
            iid_fv = _GUID("{CDE725B0-CCC9-4519-917E-325D72FAB4CE}")
            vtable_ptr = ctypes.c_void_p.from_address(sv_ptr).value
            qi_addr = ctypes.c_void_p.from_address(vtable_ptr).value  # QI at index 0
            _QI = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p,
                                     ctypes.POINTER(_GUID), ctypes.POINTER(ctypes.c_void_p))
            qi_fn = _QI(qi_addr)
            fv_ptr = ctypes.c_void_p(0)
            hr_qi = qi_fn(sv_ptr, ctypes.byref(iid_fv), ctypes.byref(fv_ptr))
            if hr_qi != 0 or not fv_ptr.value:
                return None
            try:
                # IFolderView vtable (inherits IUnknown directly):
                # QI(0), AddRef(1), Release(2), GetCurrentViewMode(3),
                # SetCurrentViewMode(4), GetFolder(5), Item(6), ItemCount(7)
                fv_vtable = ctypes.c_void_p.from_address(fv_ptr.value).value
                fn_addr = ctypes.c_void_p.from_address(fv_vtable + 7 * _vp_size).value
                _IC = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p,
                                         ctypes.c_uint, ctypes.POINTER(ctypes.c_int))
                item_count_fn = _IC(fn_addr)
                count = ctypes.c_int(0)
                hr = item_count_fn(fv_ptr.value, 0x1, ctypes.byref(count))  # SVGIO_SELECTION=1
                if hr == 0:
                    return count.value
            finally:
                # Release IFolderView
                fv_vtable = ctypes.c_void_p.from_address(fv_ptr.value).value
                rel_addr = ctypes.c_void_p.from_address(fv_vtable + 2 * _vp_size).value
                _REL = ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)
                _REL(rel_addr)(fv_ptr.value)
        finally:
            # Release IShellView
            vtable_ptr = ctypes.c_void_p.from_address(sv_ptr).value
            rel_addr = ctypes.c_void_p.from_address(vtable_ptr + 2 * _vp_size).value
            _REL = ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)
            _REL(rel_addr)(sv_ptr)
    except Exception as e:
        debug_print(f"[IEB] _get_ieb_selection_count failed: {e}")
    return None


def get_ieb_selected_paths(browser):
    """通过 IFolderView::Items(SVGIO_SELECTION) 获取 IExplorerBrowser 选中文件路径列表。"""
    paths = []
    try:
        from comtypes import GUID as _GUID
        _vp_size = ctypes.sizeof(ctypes.c_void_p)
        # 获取 IShellView
        iid_sv = _GUID("{000214E3-0000-0000-C000-000000000046}")
        ppv_sv = browser.GetCurrentView(ctypes.byref(iid_sv))
        sv_ptr = int(ppv_sv) if ppv_sv else 0
        if not sv_ptr:
            return paths
        try:
            # QI for IFolderView
            iid_fv = _GUID("{CDE725B0-CCC9-4519-917E-325D72FAB4CE}")
            vtable_ptr = ctypes.c_void_p.from_address(sv_ptr).value
            qi_addr = ctypes.c_void_p.from_address(vtable_ptr).value
            _QI = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p,
                                     ctypes.POINTER(_GUID), ctypes.POINTER(ctypes.c_void_p))
            qi_fn = _QI(qi_addr)
            fv_ptr = ctypes.c_void_p(0)
            hr_qi = qi_fn(sv_ptr, ctypes.byref(iid_fv), ctypes.byref(fv_ptr))
            if hr_qi != 0 or not fv_ptr.value:
                return paths
            try:
                fv_vtable = ctypes.c_void_p.from_address(fv_ptr.value).value
                # IFolderView::Items at vtable index 8
                # HRESULT Items(UINT uFlags, REFIID riid, void** ppv)
                iid_sia = _GUID("{B63EA76D-1F85-456F-A19C-48159EFA858B}")  # IShellItemArray
                fn_addr = ctypes.c_void_p.from_address(fv_vtable + 8 * _vp_size).value
                _ITEMS = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p,
                                            ctypes.c_uint, ctypes.POINTER(_GUID),
                                            ctypes.POINTER(ctypes.c_void_p))
                items_fn = _ITEMS(fn_addr)
                sia_ptr = ctypes.c_void_p(0)
                hr = items_fn(fv_ptr.value, 0x1, ctypes.byref(iid_sia), ctypes.byref(sia_ptr))
                if hr != 0 or not sia_ptr.value:
                    return paths
                try:
                    # IShellItemArray::GetCount at vtable index 7
                    sia_vtable = ctypes.c_void_p.from_address(sia_ptr.value).value
                    gc_addr = ctypes.c_void_p.from_address(sia_vtable + 7 * _vp_size).value
                    _GC = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p,
                                              ctypes.POINTER(ctypes.c_uint))
                    gc_fn = _GC(gc_addr)
                    count = ctypes.c_uint(0)
                    hr = gc_fn(sia_ptr.value, ctypes.byref(count))
                    if hr != 0 or count.value == 0:
                        return paths
                    # IShellItemArray::GetItemAt at vtable index 8
                    gia_addr = ctypes.c_void_p.from_address(sia_vtable + 8 * _vp_size).value
                    _GIA = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p,
                                               ctypes.c_uint, ctypes.POINTER(ctypes.c_void_p))
                    gia_fn = _GIA(gia_addr)
                    for i in range(count.value):
                        si_ptr = ctypes.c_void_p(0)
                        hr = gia_fn(sia_ptr.value, i, ctypes.byref(si_ptr))
                        if hr != 0 or not si_ptr.value:
                            continue
                        try:
                            # IShellItem::GetDisplayName at vtable index 5
                            # SIGDN_FILESYSPATH = 0x80058000
                            si_vtable = ctypes.c_void_p.from_address(si_ptr.value).value
                            gdn_addr = ctypes.c_void_p.from_address(si_vtable + 5 * _vp_size).value
                            _GDN = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p,
                                                      ctypes.c_uint, ctypes.POINTER(ctypes.c_wchar_p))
                            gdn_fn = _GDN(gdn_addr)
                            name_ptr = ctypes.c_wchar_p()
                            hr = gdn_fn(si_ptr.value, 0x80058000, ctypes.byref(name_ptr))
                            if hr == 0 and name_ptr.value:
                                paths.append(name_ptr.value)
                                ctypes.windll.ole32.CoTaskMemFree(name_ptr)
                        finally:
                            # Release IShellItem
                            si_vt = ctypes.c_void_p.from_address(si_ptr.value).value
                            rel_addr = ctypes.c_void_p.from_address(si_vt + 2 * _vp_size).value
                            _REL = ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)
                            _REL(rel_addr)(si_ptr.value)
                finally:
                    # Release IShellItemArray
                    sia_vt = ctypes.c_void_p.from_address(sia_ptr.value).value
                    rel_addr = ctypes.c_void_p.from_address(sia_vt + 2 * _vp_size).value
                    _REL = ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)
                    _REL(rel_addr)(sia_ptr.value)
            finally:
                # Release IFolderView
                fv_vt = ctypes.c_void_p.from_address(fv_ptr.value).value
                rel_addr = ctypes.c_void_p.from_address(fv_vt + 2 * _vp_size).value
                _REL = ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)
                _REL(rel_addr)(fv_ptr.value)
        finally:
            # Release IShellView
            vtable_ptr = ctypes.c_void_p.from_address(sv_ptr).value
            rel_addr = ctypes.c_void_p.from_address(vtable_ptr + 2 * _vp_size).value
            _REL = ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)
            _REL(rel_addr)(sv_ptr)
    except Exception as e:
        debug_print(f"[IEB] _get_ieb_selected_paths failed: {e}")
    return paths


def select_ieb_item_by_name(browser, filename):
    """通过 IFolderView 直接选中 IExplorerBrowser 当前视图中的项目。"""
    try:
        if not filename:
            return False
        if not browser:
            return False

        from comtypes import GUID as _GUID

        _vp_size = ctypes.sizeof(ctypes.c_void_p)
        iid_sv = _GUID("{000214E3-0000-0000-C000-000000000046}")
        ppv_sv = browser.GetCurrentView(ctypes.byref(iid_sv))
        sv_ptr = int(ppv_sv) if ppv_sv else 0
        if not sv_ptr:
            debug_print("[IEB Select] IShellView unavailable")
            return False

        def _release_interface(ptr_value):
            if not ptr_value:
                return
            vt = ctypes.c_void_p.from_address(ptr_value).value
            rel_addr = ctypes.c_void_p.from_address(vt + 2 * _vp_size).value
            _REL = ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)
            _REL(rel_addr)(ptr_value)

        def _get_display_name(si_ptr_value, sigdn):
            si_vtable = ctypes.c_void_p.from_address(si_ptr_value).value
            gdn_addr = ctypes.c_void_p.from_address(si_vtable + 5 * _vp_size).value
            _GDN = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p,
                                      ctypes.c_uint, ctypes.POINTER(ctypes.c_wchar_p))
            gdn_fn = _GDN(gdn_addr)
            name_ptr = ctypes.c_wchar_p()
            hr = gdn_fn(si_ptr_value, sigdn, ctypes.byref(name_ptr))
            if hr == 0 and name_ptr.value:
                value = name_ptr.value
                ctypes.windll.ole32.CoTaskMemFree(name_ptr)
                return value
            return None

        try:
            iid_fv = _GUID("{CDE725B0-CCC9-4519-917E-325D72FAB4CE}")
            vtable_ptr = ctypes.c_void_p.from_address(sv_ptr).value
            qi_addr = ctypes.c_void_p.from_address(vtable_ptr).value
            _QI = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p,
                                     ctypes.POINTER(_GUID), ctypes.POINTER(ctypes.c_void_p))
            qi_fn = _QI(qi_addr)
            fv_ptr = ctypes.c_void_p(0)
            hr_qi = qi_fn(sv_ptr, ctypes.byref(iid_fv), ctypes.byref(fv_ptr))
            if hr_qi != 0 or not fv_ptr.value:
                debug_print(f"[IEB Select] QI IFolderView failed: hr=0x{hr_qi & 0xFFFFFFFF:08X}")
                return False

            try:
                fv_vtable = ctypes.c_void_p.from_address(fv_ptr.value).value

                iid_sia = _GUID("{B63EA76D-1F85-456F-A19C-48159EFA858B}")
                items_addr = ctypes.c_void_p.from_address(fv_vtable + 8 * _vp_size).value
                _ITEMS = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p,
                                            ctypes.c_uint, ctypes.POINTER(_GUID),
                                            ctypes.POINTER(ctypes.c_void_p))
                items_fn = _ITEMS(items_addr)
                sia_ptr = ctypes.c_void_p(0)
                # SVGIO_ALLVIEW(0x2) | SVGIO_FLAG_VIEWORDER(0x80000000)：
                # 必须带 VIEWORDER，使枚举顺序与 IFolderView::SelectItem(iItem) 的
                # 视图索引一致；否则匹配到的索引会指向显示顺序中的另一个文件，
                # 表现为“定位到了但选中了错误的文件”。
                SVGIO_ALLVIEW_VIEWORDER = 0x2 | 0x80000000
                hr_items = items_fn(fv_ptr.value, SVGIO_ALLVIEW_VIEWORDER, ctypes.byref(iid_sia), ctypes.byref(sia_ptr))
                if hr_items != 0 or not sia_ptr.value:
                    debug_print(f"[IEB Select] Items(SVGIO_ALLVIEW) failed: hr=0x{hr_items & 0xFFFFFFFF:08X}")
                    return False

                try:
                    sia_vtable = ctypes.c_void_p.from_address(sia_ptr.value).value
                    gc_addr = ctypes.c_void_p.from_address(sia_vtable + 7 * _vp_size).value
                    _GC = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p,
                                              ctypes.POINTER(ctypes.c_uint))
                    gc_fn = _GC(gc_addr)
                    count = ctypes.c_uint(0)
                    hr_count = gc_fn(sia_ptr.value, ctypes.byref(count))
                    if hr_count != 0 or count.value == 0:
                        debug_print(f"[IEB Select] View items unavailable: hr=0x{hr_count & 0xFFFFFFFF:08X}, count={count.value}")
                        return False

                    gia_addr = ctypes.c_void_p.from_address(sia_vtable + 8 * _vp_size).value
                    _GIA = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p,
                                               ctypes.c_uint, ctypes.POINTER(ctypes.c_void_p))
                    gia_fn = _GIA(gia_addr)

                    target_index = -1
                    filename_cf = filename.casefold()
                    for i in range(count.value):
                        si_ptr = ctypes.c_void_p(0)
                        hr_item = gia_fn(sia_ptr.value, i, ctypes.byref(si_ptr))
                        if hr_item != 0 or not si_ptr.value:
                            continue
                        try:
                            item_name = _get_display_name(si_ptr.value, 0)
                            if not item_name:
                                item_path = _get_display_name(si_ptr.value, 0x80058000)
                                item_name = os.path.basename(item_path) if item_path else None
                            if item_name and item_name.casefold() == filename_cf:
                                target_index = i
                                break
                        finally:
                            _release_interface(si_ptr.value)

                    if target_index < 0:
                        debug_print(f"[IEB Select] Target not found in current view: {filename}")
                        return False

                    select_addr = ctypes.c_void_p.from_address(fv_vtable + 15 * _vp_size).value
                    _SELECT = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p,
                                                 ctypes.c_int, ctypes.c_uint)
                    select_fn = _SELECT(select_addr)
                    svsi_flags = 0x1 | 0x4 | 0x8 | 0x10
                    hr_select = select_fn(fv_ptr.value, target_index, svsi_flags)
                    if hr_select != 0:
                        debug_print(f"[IEB Select] SelectItem failed: hr=0x{hr_select & 0xFFFFFFFF:08X}, index={target_index}")
                        return False

                    return True
                finally:
                    _release_interface(sia_ptr.value)
            finally:
                _release_interface(fv_ptr.value)
        finally:
            _release_interface(sv_ptr)
    except Exception as e:
        debug_print(f"[IEB Select] Failed to select item '{filename}': {e}")
    return False



def refresh_ieb_shell_view(browser):
    """Call IShellView::Refresh() to force the DefView to re-render items. Returns True on S_OK."""
    if not browser:
        return False
    hr = None
    try:
        from comtypes import GUID as _GUID
        iid_sv = _GUID("{000214E3-0000-0000-C000-000000000046}")
        debug_print("[Performance] GetCurrentView started")
        ppv_result = browser.GetCurrentView(ctypes.byref(iid_sv))
        iface_ptr = int(ppv_result) if ppv_result else 0
        if not iface_ptr:
            return False
        try:
            # IShellView vtable layout (inherits IOleWindow):
            # [QI(0), AddRef(1), Release(2), GetWindow(3),
            #  ContextSensitiveHelp(4), TranslateAccelerator(5),
            #  EnableModeless(6), UIActivate(7), Refresh(8), ...]
            _vp_size = ctypes.sizeof(ctypes.c_void_p)
            vtable_ptr = ctypes.c_void_p.from_address(iface_ptr).value
            # Refresh is at vtable index 8
            fn_addr = ctypes.c_void_p.from_address(
                vtable_ptr + 8 * _vp_size).value
            # IShellView::Refresh(this) → HRESULT
            _REFRESH = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p)
            refresh_fn = _REFRESH(fn_addr)
            debug_print("[Performance] IShellView::Refresh started")
            started = time.monotonic()
            hr = refresh_fn(iface_ptr)
            debug_print(f"[IExplorerBrowser] IShellView::Refresh() → hr=0x{hr & 0xFFFFFFFF:08X}, "
                        f"elapsed={(time.monotonic() - started) * 1000:.0f}ms")
        finally:
            # Release the IShellView
            _vp_size = ctypes.sizeof(ctypes.c_void_p)
            vtable_ptr = ctypes.c_void_p.from_address(iface_ptr).value
            release_addr = ctypes.c_void_p.from_address(
                vtable_ptr + 2 * _vp_size).value
            _RELEASE = ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)
            _RELEASE(release_addr)(iface_ptr)
    except Exception as e:
        debug_print(f"[IExplorerBrowser] _refresh_shell_view error: {e}")
        return False
    return hr == 0
