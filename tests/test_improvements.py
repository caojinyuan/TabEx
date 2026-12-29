"""本轮优化的回归测试：标签滚轮切换、Intel HEX 错误记录、JSON 并发保存、永久删除进度与取消、交换文件名临时名。"""

import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from PyQt5.QtCore import QPoint, QPointF, Qt
from PyQt5.QtGui import QWheelEvent
from PyQt5.QtWidgets import QApplication

from tabexplorer import fileops, preview
from tabexplorer.json_store import JsonFileStore
from tabexplorer.tabbar import CustomTabBar


def _wheel(dy):
    return QWheelEvent(QPointF(5, 5), QPointF(5, 5), QPoint(0, 0), QPoint(0, dy),
                       Qt.NoButton, Qt.NoModifier, Qt.NoScrollPhase, False)


class TempDirTestCase(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.qt = QApplication.instance() or QApplication([])

    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)


class TabWheelTests(TempDirTestCase):
    def bar(self):
        bar = CustomTabBar()
        self.addCleanup(bar.deleteLater)
        for name in 'ABCD':
            bar.addTab(name)
        bar.setTabVisible(1, False)  # 模拟折叠分组中被隐藏的标签
        bar.setCurrentIndex(0)
        return bar

    def test_touchpad_small_deltas_switch_once_per_notch_and_skip_hidden_tabs(self):
        """触控板小幅滚动：累计满 120 才切换一次，且跳过隐藏标签、不展开折叠分组。"""
        bar = self.bar()
        for _ in range(3):
            bar.wheelEvent(_wheel(-30))
        self.assertEqual(bar.currentIndex(), 0)
        bar.wheelEvent(_wheel(-30))
        self.assertEqual(bar.currentIndex(), 2)
        self.assertFalse(bar.isTabVisible(1))

    def test_direction_change_discards_partial_scroll_and_mouse_notch_switches_immediately(self):
        """反向滚动清空未满一格的累计量；普通鼠标每格立即切换，到边界时停住。"""
        bar = self.bar()
        with patch('tabexplorer.tabbar.monotonic') as clock:
            clock.return_value = 10.0
            bar.wheelEvent(_wheel(-90))
            bar.wheelEvent(_wheel(60))
            self.assertEqual(bar.currentIndex(), 0)
            bar.wheelEvent(_wheel(-60))
            self.assertEqual(bar.currentIndex(), 0)
            bar.wheelEvent(_wheel(-120))
            self.assertEqual(bar.currentIndex(), 2)
            clock.return_value = 10.25
            bar.wheelEvent(_wheel(-240))
            self.assertEqual(bar.currentIndex(), 3)

    def test_fast_wheel_events_are_rate_limited_without_delayed_jumps(self):
        bar = CustomTabBar()
        self.addCleanup(bar.deleteLater)
        for name in 'ABCDE':
            bar.addTab(name)
        with patch('tabexplorer.tabbar.monotonic') as clock:
            clock.return_value = 0.0
            bar.wheelEvent(_wheel(-360))
            self.assertEqual(bar.currentIndex(), 1)
            clock.return_value = 0.099
            bar.wheelEvent(_wheel(-120))
            self.assertEqual(bar.currentIndex(), 1)
            clock.return_value = 0.1
            bar.wheelEvent(_wheel(-120))
            self.assertEqual(bar.currentIndex(), 2)
            clock.return_value = 0.21
            bar.wheelEvent(_wheel(120))
            self.assertEqual(bar.currentIndex(), 1)

    def test_partial_deltas_during_cooldown_do_not_carry_over(self):
        bar = self.bar()
        with patch('tabexplorer.tabbar.monotonic') as clock:
            clock.return_value = 10.0
            bar.wheelEvent(_wheel(-120))
            self.assertEqual(bar.currentIndex(), 2)
            clock.return_value = 10.05
            bar.wheelEvent(_wheel(-90))
            clock.return_value = 10.25
            bar.wheelEvent(_wheel(-30))
            self.assertEqual(bar.currentIndex(), 2)
            bar.wheelEvent(_wheel(-90))
            self.assertEqual(bar.currentIndex(), 3)


class IntelHexErrorTests(TempDirTestCase):
    def test_malformed_intel_hex_records_are_reported_and_valid_rows_kept(self):
        """Intel HEX：校验和、长度、类型、起始符和十六进制字符错误逐行标出，正确记录照常解析。"""
        path = self.root / 'firmware.hex'
        path.write_bytes(b':02001000AABB89\n'      # 正确
                         b':02001000AABB88\n'      # 校验和错误
                         b':03001000AABB89\n'      # 长度与数据不符
                         b':00000006FA\n'          # 不支持的记录类型
                         b'02001000AABB89\n'       # 缺少起始冒号
                         b':02001000AAZZ89\n'      # 非十六进制字符
                         b':02002000CCDD35\n'      # 正确
                         b':00000001FF\n')
        kind, rows, notice = preview.load_preview(str(path))
        self.assertEqual(kind, 'records')
        self.assertEqual(rows[0][1:], ('00', '0x00000010', '2', 'AA BB', 'OK'))
        self.assertEqual([row[-1] for row in rows[1:6]], [
            preview.tr("校验和不符"), preview.tr("记录长度不符"), preview.tr("记录类型或参数无效"),
            preview.tr("记录类型无效"), preview.tr("十六进制字符无效")])
        self.assertEqual(rows[6][2:5], ('0x00000020', '2', 'CC DD'))
        self.assertIn(preview.tr("预览范围：{} 条记录 · {} 个数据字节 · {} 条错误").format(8, 4, 5), notice)


class JsonStoreConcurrencyTests(TempDirTestCase):
    def test_overlapping_saves_use_separate_temporary_files(self):
        """同一文件的两次保存交错进行：各自使用独立临时文件，两次都成功且不留临时文件。"""
        path = self.root / 'config.json'
        first, second = JsonFileStore(path, dict), JsonFileStore(path, dict)
        real_replace = os.replace
        calls = []

        def replace(source, target):
            calls.append(source)
            if len(calls) == 1:
                self.assertTrue(second.save({'writer': 'second'}))
            real_replace(source, target)

        with patch('os.replace', side_effect=replace):
            self.assertTrue(first.save({'writer': 'first'}))
        self.assertNotEqual(calls[0], calls[1])
        self.assertEqual(path.read_text(encoding='utf-8'), '{\n  "writer": "first"\n}')
        self.assertEqual(list(self.root.glob('*.tmp')), [])


class PermanentDeleteTests(TempDirTestCase):
    def make_tree(self):
        target = self.root / 'victim'
        (target / 'sub' / 'deeper').mkdir(parents=True)
        for name in ('a.txt', 'b.txt', 'sub/c.txt', 'sub/deeper/d.txt'):
            (target / name).write_text('x', encoding='utf-8')
        return target

    def test_progress_total_covers_every_deleted_entry(self):
        """永久删除目录：进度总量包含目录内所有条目，完成时进度恰好 100%，不会超过总量。"""
        target = self.make_tree()
        worker = fileops.FileBatchOpWorker('permanent_delete', [str(target)])
        progress = []
        worker.progress.connect(lambda op, done, total, name: progress.append((done, total)))
        worker._last_progress_at = float('-inf')
        worker.run()
        self.assertFalse(target.exists())
        self.assertEqual((worker.ok_count, worker.fail_count), (1, 0))
        self.assertEqual(worker.done_units, worker.total_units)
        self.assertTrue(all(done <= total for done, total in progress))

    def test_cancel_during_directory_scan_deletes_nothing(self):
        """扫描待删除目录时取消：立即停止，不删除任何文件。"""
        target = self.make_tree()
        worker = fileops.FileBatchOpWorker('permanent_delete', [str(target)])
        real_walk = os.walk
        scanned = []

        def walk(*args, **kwargs):
            for entry in real_walk(*args, **kwargs):
                scanned.append(entry[0])
                yield entry
                worker.request_cancel()

        with patch.object(fileops.os, 'walk', side_effect=walk):
            worker.run()
        self.assertTrue(worker.cancelled)
        self.assertEqual(worker.ok_count, 0)
        self.assertEqual(len(scanned), 2, '取消后应在读取下一层目录时立即停止扫描')
        self.assertEqual(sorted(p.name for p in target.rglob('*')),
                         ['a.txt', 'b.txt', 'c.txt', 'd.txt', 'deeper', 'sub'])


class SwapFilenameTests(TempDirTestCase):
    def test_intermediate_name_keeps_original_file_name(self):
        """交换文件名的中间临时名包含原文件名，中途中断时用户仍能认出文件。"""
        first, second = self.root / 'first.txt', self.root / 'second.txt'
        first.write_text('1', encoding='utf-8')
        second.write_text('2', encoding='utf-8')
        real_rename = os.rename
        targets = []

        def rename(source, target):
            targets.append(os.path.basename(target))
            real_rename(source, target)

        with patch.object(fileops.os, 'rename', side_effect=rename):
            fileops._swap_filenames([str(first), str(second)])
        self.assertRegex(targets[0], r'^\.tabex-swap-[0-9a-f]{8}-first\.txt$')
        self.assertEqual(first.read_text(encoding='utf-8'), '2')
        self.assertEqual(sorted(p.name for p in self.root.iterdir()), ['first.txt', 'second.txt'])


class BatchRenamePlanTests(TempDirTestCase):
    def test_regex_groups_case_and_numbering_template(self):
        """正则分组替换、忽略大小写、主文件名大小写转换与补零编号按文件名顺序生成。"""
        from tabexplorer.batch_rename import build_rename_rows, plan_from_rows
        paths = [r'C:\w\IMG_0002 beach.JPG', r'C:\w\img_0001 sea.jpg']
        rows = build_rename_rows(paths, r'img_(\d+) (\w+)', r'\2-\1', use_regex=True, match_case=False,
                                 case_mode='title', template='{n:3}_{name}{ext}', start=7)
        self.assertEqual(plan_from_rows(rows), {
            r'C:\w\img_0001 sea.jpg': r'C:\w\007_Sea-0001.jpg',
            r'C:\w\IMG_0002 beach.JPG': r'C:\w\008_Beach-0002.JPG'})

    def test_duplicate_targets_flag_both_rows_and_case_only_rename_is_allowed(self):
        """两个文件改成同一名称时两行都报冲突；只改大小写不视为与自身冲突。"""
        from tabexplorer.batch_rename import build_rename_rows, plan_from_rows
        rows = build_rename_rows([r'C:\w\a1.txt', r'C:\w\a2.txt'], r'\d', '', use_regex=True)
        self.assertTrue(all(error for _source, _target, error in rows))
        with self.assertRaises(ValueError):
            plan_from_rows(rows)
        rows = build_rename_rows([r'C:\w\readme.md'], case_mode='upper')
        self.assertEqual(plan_from_rows(rows), {r'C:\w\readme.md': r'C:\w\README.md'})

    def test_dialog_previews_live_and_blocks_invalid_names(self):
        """对话框实时预览：非法名称时“重命名”按钮不可用，修正后可用并返回计划。"""
        from PyQt5.QtWidgets import QDialogButtonBox
        from tabexplorer.batch_rename import BatchRenameDialog
        dialog = BatchRenameDialog([r'C:\w\draft.txt'])
        self.addCleanup(dialog.deleteLater)
        ok = dialog.buttons.button(QDialogButtonBox.Ok)
        self.assertFalse(ok.isEnabled())
        dialog.find_edit.setText('draft')
        dialog.replace_edit.setText('a:b')
        dialog.refresh_preview()
        self.assertFalse(ok.isEnabled())
        dialog.replace_edit.setText('final')
        dialog.refresh_preview()
        self.assertTrue(ok.isEnabled())
        self.assertEqual(dialog.plan(), {r'C:\w\draft.txt': r'C:\w\final.txt'})

    def test_accept_uses_latest_input_even_before_preview_refreshes(self):
        """输入后立即确认（防抖预览尚未刷新）时按最新输入执行；最新输入非法则不接受。"""
        from tabexplorer.batch_rename import BatchRenameDialog
        dialog = BatchRenameDialog([r'C:\w\report.txt'])
        self.addCleanup(dialog.deleteLater)
        dialog.find_edit.setText('report')
        dialog.replace_edit.setText('a')
        dialog.refresh_preview()
        dialog.replace_edit.setText('archive')
        dialog.accept()
        self.assertEqual(dialog.result(), dialog.Accepted)
        self.assertEqual(dialog.plan(), {r'C:\w\report.txt': r'C:\w\archive.txt'})
        dialog.setResult(0)
        dialog.replace_edit.setText('bad|name')
        dialog.accept()
        self.assertEqual(dialog.result(), 0)


class MoveAndUndoTests(TempDirTestCase):
    def pump_until(self, predicate):
        import time
        deadline = time.monotonic() + 10
        while not predicate() and time.monotonic() < deadline:
            self.qt.processEvents()
            time.sleep(0.01)
        self.assertTrue(predicate())

    def test_move_records_pairs_skips_conflicts_and_rejects_nesting(self):
        """移动：成功项记录（新位置, 原位置）；冲突选择跳过的保留原地；目录不能移进自身。"""
        source, target = self.root / 'src', self.root / 'dst'
        (source / 'folder').mkdir(parents=True)
        target.mkdir()
        (source / 'a.txt').write_text('a', encoding='utf-8')
        (source / 'b.txt').write_text('b', encoding='utf-8')
        (target / 'b.txt').write_text('old', encoding='utf-8')
        worker = fileops.FileBatchOpWorker(
            'move', [str(source / 'a.txt'), str(source / 'b.txt')], str(target))
        worker.conflict_actions = {str(source / 'b.txt'): 'skip'}
        worker.run()
        self.assertEqual(worker.moved, [(str(target / 'a.txt'), str(source / 'a.txt'))])
        self.assertEqual((target / 'a.txt').read_text(encoding='utf-8'), 'a')
        self.assertTrue((source / 'b.txt').exists())
        self.assertEqual((worker.ok_count, worker.skipped_count), (1, 1))
        nested = fileops.FileBatchOpWorker('move', [str(source)], str(source / 'folder'))
        nested.run()
        self.assertEqual((nested.ok_count, nested.fail_count), (0, 1))
        self.assertTrue((source / 'folder').is_dir())

    def test_cross_volume_move_copies_then_removes_source(self):
        """跨盘移动（系统拒绝直接重命名）：先复制文件和目录内容，成功后才删除来源。"""
        source, target = self.root / 'src', self.root / 'dst'
        (source / 'tree' / 'inner').mkdir(parents=True)
        target.mkdir()
        (source / 'single.bin').write_bytes(b'\x01\x02')
        (source / 'tree' / 'inner' / 'deep.txt').write_text('deep', encoding='utf-8')
        real_rename = os.rename

        def rename(src, dst):
            if os.path.dirname(src) == str(source):
                raise OSError(18, 'not same device', src, 17, dst)
            return real_rename(src, dst)

        worker = fileops.FileBatchOpWorker('move', [str(source / 'single.bin'), str(source / 'tree')], str(target))
        with patch.object(fileops.os, 'rename', side_effect=rename):
            worker.run()
        self.assertEqual((worker.ok_count, worker.fail_count), (2, 0))
        self.assertEqual((target / 'single.bin').read_bytes(), b'\x01\x02')
        self.assertEqual((target / 'tree' / 'inner' / 'deep.txt').read_text(encoding='utf-8'), 'deep')
        self.assertEqual(list(source.iterdir()), [])

    def test_case_only_rename_succeeds(self):
        """只改大小写的重命名（Windows 视为同一路径）不被当作目标已存在。"""
        path = self.root / 'readme.md'
        path.write_text('x', encoding='utf-8')
        target = str(self.root / 'README.md')
        worker = fileops.FileBatchOpWorker('rename', [str(path)])
        worker.rename_plan = {str(path): target}
        worker.run()
        self.assertEqual(worker.ok_count, 1)
        self.assertEqual([p.name for p in self.root.iterdir()], ['README.md'])

    def undo_host(self, panel):
        import types
        from unittest.mock import Mock
        from tabexplorer.mainwindow import MainWindow
        host = types.SimpleNamespace(get_file_task_service=lambda: panel.service, show_file_tasks=Mock())
        return lambda entry_id=None: MainWindow.undo_last_file_operation(host, entry_id)

    def test_undo_restores_last_move_once_and_refuses_when_files_changed(self):
        """撤销：把最近一次移动的文件移回原处，只能撤销一次；文件被改动后拒绝撤销并提示。"""
        from tabexplorer import mainwindow
        source, target = self.root / 'src', self.root / 'dst'
        source.mkdir()
        target.mkdir()
        (source / 'a.txt').write_text('a', encoding='utf-8')
        panel = fileops.FileTaskPanel(None)
        self.addCleanup(panel.deleteLater)
        panel.start_task('move', [str(source / 'a.txt')], str(target))
        self.pump_until(lambda: not panel.has_running_tasks())
        undo = self.undo_host(panel)
        with patch.object(mainwindow, '_confirm_file_preview', return_value=True), \
                patch.object(mainwindow, 'show_toast') as toast:
            (target / 'a.txt').rename(target / 'renamed.txt')
            undo()
            self.assertEqual(toast.call_args.args[1], mainwindow.tr("无法撤销"))
            (target / 'renamed.txt').rename(target / 'a.txt')
            undo()
            self.pump_until(lambda: not panel.has_running_tasks())
            self.assertEqual((source / 'a.txt').read_text(encoding='utf-8'), 'a')
            self.assertFalse((target / 'a.txt').exists())
            undo()
            self.assertEqual(toast.call_args.args[2], mainwindow.tr("没有可撤销的文件操作"))


class TransferToOtherPaneTests(TempDirTestCase):
    def host(self, split_active=True):
        import types
        from unittest.mock import Mock
        from tabexplorer.mainwindow import MainWindow
        left = types.SimpleNamespace(current_path=str(self.root / 'L'), _run_file_batch_op=Mock(),
                                     _get_selected_paths=lambda: [str(self.root / 'L' / 'a.txt')],
                                     _is_slow_path=lambda path: False)
        right = types.SimpleNamespace(current_path=str(self.root / 'R'), _is_slow_path=lambda path: False)
        (self.root / 'L').mkdir()
        (self.root / 'R').mkdir()
        (self.root / 'L' / 'a.txt').write_text('a', encoding='utf-8')
        host = types.SimpleNamespace(_get_split_pane=lambda: right if split_active else None,
                                     get_active_pane=lambda: left, get_current_tab_widget=lambda: left,
                                     _guard_shortcuts_after_modal=Mock())
        host._transfer_selection_to_other_pane = types.MethodType(MainWindow._transfer_selection_to_other_pane, host)
        return host, left

    def test_move_targets_the_other_side_directory(self):
        """分屏时移动选中项：以另一侧当前目录为目标启动后台移动。"""
        from tabexplorer.mainwindow import MainWindow
        host, left = self.host()
        MainWindow.move_selection_to_other_pane(host)
        left._run_file_batch_op.assert_called_once_with(
            'move', [str(self.root / 'L' / 'a.txt')], str(self.root / 'R'), conflict_actions={})

    def test_without_split_view_nothing_starts(self):
        """未分屏时提示先开启分屏，不启动任何任务。"""
        from tabexplorer import mainwindow
        host, left = self.host(split_active=False)
        with patch.object(mainwindow, 'show_toast') as toast:
            mainwindow.MainWindow.copy_selection_to_other_pane(host)
        left._run_file_batch_op.assert_not_called()
        self.assertEqual(toast.call_args.args[2], mainwindow.tr('请先开启左右分屏'))


class FolderSizeTests(TempDirTestCase):
    def test_counts_nested_files_and_does_not_follow_junctions(self):
        """统计嵌套文件夹的文件数、文件夹数和字节数；目录联接不跟随，避免重复计数或死循环。"""
        import _winapi
        from tabexplorer.workers import FolderSizeWorker
        root = self.root / 'data'
        (root / 'sub').mkdir(parents=True)
        (root / 'one.bin').write_bytes(b'x' * 10)
        (root / 'sub' / 'two.bin').write_bytes(b'y' * 32)
        _winapi.CreateJunction(str(root), str(root / 'sub' / 'loop'))
        results = []
        worker = FolderSizeWorker([str(root), str(root / 'one.bin')])
        worker.completed.connect(lambda *args: results.append(args))
        worker.run()
        self.assertEqual(results, [(3, 2, 52, [])])

    def test_sizes_above_two_gib_are_not_truncated(self):
        """超过 2 GiB 的大小经信号传到界面时不被截断为 32 位整数。"""
        import types
        from tabexplorer import workers
        size = 5 * 1024 ** 3
        results = []
        worker = workers.FolderSizeWorker([r'C:\huge.iso'])
        worker.completed.connect(lambda *args: results.append(args))
        with patch.object(workers.os.path, 'isdir', return_value=False), \
                patch.object(workers.os, 'stat', return_value=types.SimpleNamespace(st_size=size)):
            worker.run()
        self.assertEqual(results, [(1, 0, size, [])])


if __name__ == '__main__':
    unittest.main()
