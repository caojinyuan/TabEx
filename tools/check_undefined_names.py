"""Report names a module loads globally that are neither defined, imported, nor builtins."""

import ast
import builtins
from pathlib import Path
import sys


def undefined(path):
    tree = ast.parse(Path(path).read_text(encoding='utf-8'))
    defined = set(dir(builtins)) | {'__file__', '__name__', '__doc__'}
    for node in ast.walk(tree):
        if isinstance(node, (ast.Import, ast.ImportFrom)):
            defined |= {(a.asname or a.name).split('.')[0] for a in node.names}
        elif isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
            defined.add(node.name)
        elif isinstance(node, ast.Name) and isinstance(node.ctx, (ast.Store, ast.Del)):
            defined.add(node.id)
        elif isinstance(node, ast.arg):
            defined.add(node.arg)
        elif isinstance(node, ast.ExceptHandler) and node.name:
            defined.add(node.name)
    return sorted({n.id for n in ast.walk(tree) if isinstance(n, ast.Name)
                   and isinstance(n.ctx, ast.Load) and n.id not in defined})


if __name__ == '__main__':
    bad = False
    for path in sys.argv[1:]:
        names = undefined(path)
        if names:
            bad = True
            print(f'{path}: {", ".join(names)}')
    sys.exit(1 if bad else 0)
