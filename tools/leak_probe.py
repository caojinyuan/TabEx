"""Repeat individual UI/file-task operations and report private memory growth per iteration.

    python tools/leak_probe.py [iterations]
"""

import gc
import os
from pathlib import Path
import sys
import tempfile
import time

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))


def private_mb():
    from tabexplorer.system import get_process_resources
    return (get_process_resources() or {}).get('commit_mb', 0.0)


def main():
    iterations = int(sys.argv[1]) if len(sys.argv) > 1 else 60
    temporary = Path(tempfile.mkdtemp(prefix='tabex-leak-'))
    os.environ['TABEX_DATA_DIR'] = str(temporary)
    from PyQt5.QtWidgets import QApplication, QWidget
    app = QApplication.instance() or QApplication([])
    from tabexplorer import fileops, updates
    from unittest import mock
    owner = QWidget()
    owner.config = {}
    (temporary / 'src').mkdir()
    (temporary / 'dst').mkdir()
    (temporary / 'src' / 'a.bin').write_bytes(os.urandom(256 * 1024))
    trash = temporary / 'trash'
    trash.mkdir()
    counter = iter(range(1 << 30))

    def fake_trash(path):
        os.replace(path, trash / f'{next(counter)}')

    panel = fileops.FileTaskPanel(owner)

    def pump(predicate=lambda: False, timeout=5):
        deadline = time.monotonic() + timeout
        while time.monotonic() < deadline:
            app.processEvents()
            if predicate():
                return
            time.sleep(0.005)

    def conflict_dialog():
        dialog = fileops.CopyConflictDialog([str(temporary / 'src' / 'a.bin')], str(temporary / 'dst'), owner)
        dialog.set_all('newer')
        dialog.close()
        dialog.deleteLater()

    def update_dialog():
        dialog = updates.show_update_dialog(owner, {'version': '99.0', 'url': '', 'manifest': None})
        dialog.close()

    def copy_overwrite():
        (temporary / 'dst' / 'a.bin').write_bytes(b'old')
        with mock.patch('send2trash.send2trash', fake_trash):
            panel.start_task('copy', [str(temporary / 'src' / 'a.bin')], str(temporary / 'dst'),
                             conflict_actions={str(temporary / 'src' / 'a.bin'): 'overwrite'})
            pump(lambda: not panel.has_running_tasks())
        panel.clear_completed()

    def pause_resume():
        (temporary / 'dst' / 'a.bin').unlink(missing_ok=True)
        panel.set_speed_limit(1 << 20, persist=False)
        panel.start_task('copy', [str(temporary / 'src' / 'a.bin')], str(temporary / 'dst'))
        panel.table.setCurrentItem(panel.records[-1]['row'])
        panel.toggle_pause_selected()
        pump(timeout=0.05)
        panel.toggle_pause_selected()
        pump(lambda: not panel.has_running_tasks())
        panel.set_speed_limit(0, persist=False)
        panel.clear_completed()

    def mock_patch_only():
        with mock.patch('tabexplorer.mainwindow._confirm_file_preview', return_value=True):
            pass

    import types
    from tabexplorer.mainwindow import MainWindow
    host = types.SimpleNamespace(get_file_task_panel=lambda: panel, show_file_tasks=lambda: None)

    def move_and_undo():
        moving = temporary / 'src' / 'move.txt'
        moving.write_text('m', encoding='utf-8')
        panel.start_task('move', [str(moving)], str(temporary / 'dst'))
        pump(lambda: not panel.has_running_tasks())
        with mock.patch('tabexplorer.mainwindow._confirm_file_preview', return_value=True):
            MainWindow.undo_last_file_operation(host)
        pump(lambda: not panel.has_running_tasks())
        moving.unlink(missing_ok=True)
        panel.clear_completed()

    from PyQt5.QtCore import QCoreApplication, QEvent

    def flush_deletes():
        QCoreApplication.sendPostedEvents(None, QEvent.DeferredDelete)

    def bare_dialog():
        from PyQt5.QtWidgets import QDialog
        dialog = QDialog(owner)
        dialog.close()
        dialog.deleteLater()

    def styled_dialog():
        from PyQt5.QtWidgets import QDialog
        from tabexplorer import theme
        dialog = QDialog(owner)
        theme.bind_style(dialog, theme.DIALOG_CSS)
        dialog.close()
        dialog.deleteLater()

    def conflict_flush():
        conflict_dialog()
        flush_deletes()

    from PyQt5.QtCore import QThread, pyqtSignal

    class Plain(QThread):
        done = pyqtSignal(str, int, int, list)

        def run(self):
            self.done.emit('x', 1, 0, [])

    def plain_thread():
        thread = Plain(owner)
        thread.done.connect(lambda *args: None)
        thread.finished.connect(thread.deleteLater)
        thread.start()
        thread.wait()

    def noop_worker():
        worker = fileops.FileBatchOpWorker('rename', [], None, owner)
        worker.finished.connect(worker.deleteLater)
        worker.start()
        worker.wait()

    def panel_noop_task():
        panel.start_task('rename', [], rename_plan={})
        pump(lambda: not panel.has_running_tasks())
        panel.clear_completed()

    def panel_noop_task_no_toast():
        with mock.patch.object(fileops, 'show_toast', lambda *a, **k: None):
            panel_noop_task()

    def toast_only():
        from tabexplorer.widgets import show_toast
        show_toast(owner, 'x', 'y')

    def panel_hidden_rows():
        from PyQt5.QtWidgets import QTreeWidgetItem
        row = QTreeWidgetItem(['a', 'b', 'c', 'd'])
        panel.table.addTopLevelItem(row)
        panel.table.setCurrentItem(row)
        panel.table.takeTopLevelItem(panel.table.indexOfTopLevelItem(row))

    def theme_cycle():
        from tabexplorer import theme
        saved = theme._current.id
        for tid in ('obsidian', 'alabaster', saved):
            theme.set_theme(tid)

    def rename_dialog():
        from tabexplorer.batch_rename import BatchRenameDialog
        dialog = BatchRenameDialog([str(temporary / 'src' / 'a.bin')], owner)
        dialog.apply_preset('lower')
        dialog.close()
        dialog.deleteLater()

    def quick_find_dialog():
        from tabexplorer.commands import QuickFindPalette
        dialog = QuickFindPalette(owner, str(temporary / 'src'), lambda _name: None)
        dialog.query.setText('a')
        pump(lambda: dialog.results.topLevelItemCount() > 0)
        dialog.reject()
        dialog.deleteLater()

    def compare_dialog():
        dialog = fileops.DirectoryCompareDialog(owner, str(temporary / 'src'), str(temporary / 'dst'))
        dialog.start_compare()
        pump(lambda: not dialog.running)
        dialog.close()
        dialog.deleteLater()

    print('children before', len(owner.children()))
    only = set(sys.argv[2:])
    steps = (('panel_noop_task_no_toast', panel_noop_task_no_toast), ('toast_only', toast_only),
             ('panel_hidden_rows', panel_hidden_rows), ('plain_thread', plain_thread), ('noop_worker', noop_worker), ('panel_noop_task', panel_noop_task),
             ('bare_dialog', bare_dialog), ('styled_dialog', styled_dialog),
             ('conflict_dialog', conflict_dialog), ('update_dialog', update_dialog),
                       ('copy_overwrite', copy_overwrite), ('pause_resume', pause_resume),
             ('mock_patch', mock_patch_only), ('move_and_undo', move_and_undo),
             ('theme_cycle', theme_cycle), ('rename_dialog', rename_dialog),
             ('quick_find_dialog', quick_find_dialog), ('compare_dialog', compare_dialog))
    for name, step in steps:
        if only and name not in only:
            continue
        for _ in range(5):
            step()
        pump(timeout=0.2)
        gc.collect()
        before = private_mb()
        from PyQt5.QtCore import QEventLoop, QTimer
        for _ in range(iterations):
            step()
            loop = QEventLoop()
            QTimer.singleShot(15, loop.quit)
            loop.exec_()
        pump(timeout=0.5)
        gc.collect()
        app.processEvents()
        after = private_mb()
        print(f'{name:16s} {(after - before) * 1024 / iterations:8.1f} KB/iter  ({before:.1f} -> {after:.1f} MB)'
              f'  owner children={len(owner.children())}')
        sys.stdout.flush()


if __name__ == '__main__':
    main()
