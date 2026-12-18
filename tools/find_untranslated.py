"""List tr("...") literals in tabexplorer/ that have no English translation (static scan)."""

import ast
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PACKAGE = ROOT / 'tabexplorer'


def translations():
    tree = ast.parse((PACKAGE / 'i18n.py').read_text(encoding='utf-8'))
    for node in tree.body:
        if isinstance(node, ast.Assign) and any(getattr(t, 'id', '') == '_LANG_EN' for t in node.targets):
            return {key.value for key in node.value.keys if isinstance(key, ast.Constant)}
    return set()


def tr_literals(files=None):
    found = {}
    for path in files or sorted(PACKAGE.glob('*.py')):
        tree = ast.parse(Path(path).read_text(encoding='utf-8'))
        for node in ast.walk(tree):
            if (isinstance(node, ast.Call) and getattr(node.func, 'id', None) == 'tr' and node.args
                    and isinstance(node.args[0], ast.Constant) and isinstance(node.args[0].value, str)):
                found.setdefault(node.args[0].value, f'{Path(path).name}:{node.lineno}')
    return found


def has_cjk(text):
    return any('\u4e00' <= ch <= '\u9fff' for ch in text)


def missing(files=None):
    known = translations()
    return {text: where for text, where in tr_literals(files).items() if has_cjk(text) and text not in known}


if __name__ == '__main__':
    files = [Path(arg) for arg in sys.argv[1:]] or None
    result = missing(files)
    for text, where in sorted(result.items(), key=lambda item: item[1]):
        print(f'{where}\t{text}')
    print(f'{len(result)} untranslated', file=sys.stderr)
