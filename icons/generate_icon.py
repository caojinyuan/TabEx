#!/usr/bin/env python3
"""重新生成 icons/TabEx.ico 与 icons/TabEx.png。图标的绘制逻辑只在 tabexplorer/app_icon.py 中维护，不依赖 Pillow。"""

import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from PyQt5.QtWidgets import QApplication  # noqa: E402

from tabexplorer.app_icon import ICON_SIZES, write_ico, write_png  # noqa: E402


def main():
    app = QApplication.instance() or QApplication([])  # noqa: F841
    folder = os.path.dirname(os.path.abspath(__file__))
    ico = write_ico(os.path.join(folder, 'TabEx.ico'))
    png = write_png(os.path.join(folder, 'TabEx.png'))
    print(f'icon written: {ico} ({os.path.getsize(ico)} bytes)')
    print(f'png written:  {png} ({os.path.getsize(png)} bytes)')
    print('sizes: ' + ', '.join(f'{size}x{size}' for size in ICON_SIZES))


if __name__ == '__main__':
    main()
