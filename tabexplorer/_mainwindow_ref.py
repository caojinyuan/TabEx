"""主窗口 mixin 访问 mainwindow 模块全局名的延迟代理。

mixin 模块被 mainwindow 导入，不能在模块顶层反向 `from . import mainwindow`（单独先导入 mixin 时会循环导入）。
这里在每次属性访问时才取 tabexplorer.mainwindow，因此测试对 `tabexplorer.mainwindow.<name>` 的 patch 同样生效。
"""

import importlib


class _MainWindowModule:
    __slots__ = ()

    def __getattr__(self, name):
        return getattr(importlib.import_module('tabexplorer.mainwindow'), name)


mainwindow_module = _MainWindowModule()
