"""TabEx 回归测试的共享辅助：从功能模块源码按名称提取类或函数，避免单元测试启动整个应用。

原 test_regressions.py 已按子系统拆分为 test_regressions_*.py，各文件从这里导入公共辅助。
本文件不以 test 开头，不会被 unittest discover 当作测试模块收集。
"""

import ast

from app_modules import MODULE_FILES, ROOT, app, patch_all


__all__ = ['MODULE_FILES', 'ROOT', 'TREES', 'app', 'load_definitions', 'patch_all']

TREES = [(path, ast.parse(path.read_text(encoding='utf-8'))) for path in MODULE_FILES]


def load_definitions(names, **namespace):
    """从各功能模块提取指定类或函数，注入测试依赖，避免单元测试启动整个应用。"""
    for path, tree in TREES:
        selected = [node for node in tree.body
                    if isinstance(node, (ast.ClassDef, ast.FunctionDef)) and node.name in names]
        if selected:
            exec(compile(ast.Module(body=selected, type_ignores=[]), str(path), 'exec'), namespace)
    return namespace
