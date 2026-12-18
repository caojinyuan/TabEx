"""Report duplicate keys in TabEx translation dictionaries (static scan, no imports)."""

import ast
import sys
from pathlib import Path

I18N = Path(__file__).resolve().parent.parent / 'tabexplorer' / 'i18n.py'


def _entries(path):
    tree = ast.parse(path.read_text(encoding='utf-8'))
    for node in ast.walk(tree):
        if not isinstance(node, ast.Dict):
            continue
        seen = {}
        for key, value in zip(node.keys, node.values):
            if isinstance(key, ast.Constant) and isinstance(key.value, str):
                previous = seen.get(key.value)
                if previous is not None:
                    yield key.value, previous, (key, value)
                seen[key.value] = (key, value)


def duplicate_keys(path=I18N):
    return [(text, first[0].lineno, again[0].lineno) for text, first, again in _entries(path)]


def remove_duplicates(path=I18N):
    """Delete the shadowed (earlier) entry of every duplicate so runtime behaviour is unchanged."""
    lines = path.read_text(encoding='utf-8').splitlines(keepends=True)
    doomed = set()
    for _text, first, _again in _entries(path):
        key, value = first
        doomed.update(range(key.lineno - 1, value.end_lineno))
    path.write_text(''.join(line for index, line in enumerate(lines) if index not in doomed), encoding='utf-8')
    return len(doomed)


if __name__ == '__main__':
    if '--fix' in sys.argv:
        print(f'removed {remove_duplicates()} line(s)')
    duplicates = duplicate_keys()
    for key, first, again in duplicates:
        print(f'{again}: duplicate of line {first}: {key!r}')
    sys.exit(1 if duplicates else 0)
