#!/usr/bin/env python3
"""重新生成 icons/TabEx.ico。图标的绘制逻辑只在 tabexplorer/app_icon.py 中维护，不依赖 Pillow。"""

import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from tabexplorer.app_icon import ICON_SIZES, write_ico  # noqa: E402


def main():
    target = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'TabEx.ico')
    write_ico(target)
    print(f'icon written: {target} ({os.path.getsize(target)} bytes)')
    print('sizes: ' + ', '.join(f'{size}x{size}' for size in ICON_SIZES))


if __name__ == '__main__':
    main()
