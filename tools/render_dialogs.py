"""Render key TabEx dialogs to PNG for visual review (no user data, temporary files only).

    python tools/render_dialogs.py [output_dir] [--lang en|zh] [--theme NAME]
"""

import argparse
import os
from pathlib import Path
import sys
import tempfile
import time

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))


def main(argv=None):
    parser = argparse.ArgumentParser()
    parser.add_argument('output', nargs='?', type=Path, default=ROOT / 'artifacts' / 'ui')
    parser.add_argument('--lang', default='zh')
    parser.add_argument('--theme', default='')
    options = parser.parse_args(argv)
    options.output.mkdir(parents=True, exist_ok=True)
    temporary = tempfile.mkdtemp(prefix='tabex-render-')
    os.environ['TABEX_DATA_DIR'] = temporary
    from PyQt5.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    from tabexplorer import i18n, theme
    i18n._set_app_language(options.lang)
    if options.theme:
        theme.apply_theme(options.theme) if hasattr(theme, 'apply_theme') else None
    app.setFont(theme.ui_font(theme.UI_FONT_POINT_SIZE))
    from tabexplorer import fileops, updates

    def save(widget, name):
        widget.show()
        for _ in range(5):
            app.processEvents()
            time.sleep(0.02)
        path = options.output / f'{name}-{options.lang}.png'
        widget.grab().save(str(path))
        print(path)
        widget.close()

    root = Path(temporary)
    (root / 'src').mkdir()
    (root / 'dst').mkdir()
    sources = []
    for index, name in enumerate(('report-final.docx', 'photo_2026.jpg', 'build output folder')):
        source, target = root / 'src' / name, root / 'dst' / name
        if 'folder' in name:
            source.mkdir()
            target.mkdir()
        else:
            source.write_bytes(b'x' * (1000 * (index + 1) ** 4))
            target.write_bytes(b'y' * 1500)
            old = time.time() - 86400 * (index + 1)
            os.utime(target, (old, old))
        sources.append(str(source))
    dialog = fileops.CopyConflictDialog(sources, str(root / 'dst'))
    save(dialog, 'conflict')

    panel = fileops.FileTaskPanel(None)
    panel.resize(980, 380)
    from PyQt5.QtWidgets import QTreeWidgetItem, QStyle
    rows = [('复制', r'D:\Projects\release', '运行中', '1.2 GB / 3.4 GB  58 MB/s  剩余 38 秒'),
            ('移动', r'E:\Archive\2026', '已暂停', '220 MB / 900 MB'),
            ('复制', r'C:\work\destination', '全部成功：成功 12 项，失败 0 项', '128 MB')]
    for op, location, state, progress in rows:
        row = QTreeWidgetItem([i18n.tr(op), location, i18n.tr(state) if '：' not in state else state, progress])
        panel.table.addTopLevelItem(row)
    panel.table.topLevelItem(2).setIcon(2, panel.style().standardIcon(QStyle.SP_DialogApplyButton))
    save(panel, 'tasks')

    result = {'version': '4.54', 'url': updates.UPDATE_RELEASES_PAGE,
              'manifest': {'version': '4.54', 'package': {'size': 52_000_000, 'sha256': '0' * 64},
                           'notes': '- 应用内下载与安装更新（Ed25519 签名校验）\n- 文件冲突对话框：替换 / 跳过 / 保留两者 / 较新者替换\n'
                                    '- 后台任务暂停、继续与限速\n- 统一撤销：复制、移动、重命名、回收、新建'}}
    from PyQt5.QtWidgets import QWidget
    owner = QWidget()
    update_dialog = updates.show_update_dialog(owner, result)
    save(update_dialog, 'update')

    from tabexplorer import settings, persistence
    config = persistence.ConfigStore(os.path.join(temporary, 'config.json')).load()
    try:
        dialog = settings.SettingsDialog(config, None)
    except Exception as error:  # settings may need a full main window in some versions
        print(f'settings dialog skipped: {error}')
        return 0
    dialog.resize(820, 640)
    for index in range(dialog.settings_tabs.count()):
        dialog.settings_tabs.setCurrentIndex(index)
        save(dialog, f'settings-{index}')
    return 0


if __name__ == '__main__':
    sys.exit(main())
