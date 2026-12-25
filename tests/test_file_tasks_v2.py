"""文件任务重构（v4.54）：冲突替换/较新者替换、暂停与限速、统一撤销记录、回收站元数据解析。

全部在临时目录中运行；替换操作中“移入回收站”用 mock 代替，不触碰真实回收站。
"""

import os
from pathlib import Path
import struct
import tempfile
import threading
import time
import types
import unittest
from unittest.mock import Mock, patch

from PyQt5.QtWidgets import QApplication

from tabexplorer import fileops, undo_journal


class TempDir(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.qt = QApplication.instance() or QApplication([])

    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.root = Path(self._tmp.name)
        self.trash = self.root / '_trash'
        self.trash.mkdir()

    def tearDown(self):
        self._tmp.cleanup()

    def fake_send2trash(self, path):
        os.rename(path, self.trash / (os.path.basename(path) + '-' + str(time.monotonic_ns())))

    def pump_until(self, predicate, timeout=10):
        deadline = time.monotonic() + timeout
        while not predicate() and time.monotonic() < deadline:
            self.qt.processEvents()
            time.sleep(0.01)
        self.assertTrue(predicate())


class ConflictTests(TempDir):
    def setup_pair(self, name='a.txt', new='new', old='old'):
        source, target = self.root / 'src', self.root / 'dst'
        source.mkdir(exist_ok=True)
        target.mkdir(exist_ok=True)
        (source / name).write_text(new, encoding='utf-8')
        (target / name).write_text(old, encoding='utf-8')
        return source, target

    def test_copy_overwrite_replaces_and_recycles_old_target(self):
        """替换：新内容完整写入后才把旧目标移入回收站，并记录以便撤销还原。"""
        source, target = self.setup_pair()
        worker = fileops.FileBatchOpWorker('copy', [str(source / 'a.txt')], str(target))
        worker.conflict_actions = {str(source / 'a.txt'): 'overwrite'}
        with patch('send2trash.send2trash', side_effect=self.fake_send2trash):
            worker.run()
        self.assertEqual((worker.ok_count, worker.fail_count), (1, 0))
        self.assertEqual((target / 'a.txt').read_text(encoding='utf-8'), 'new')
        self.assertEqual([path for path, _since in worker.replaced], [str(target / 'a.txt')])
        self.assertEqual(len(list(self.trash.iterdir())), 1)
        self.assertEqual(worker.created, [str(target / 'a.txt')])
        self.assertFalse([p for p in target.iterdir() if p.name.startswith('.tabex-')])

    def test_copy_overwrite_directory_merges_nothing_and_replaces_whole(self):
        """目录替换：整个旧目录移入回收站，新目录完整复制，不做逐文件合并。"""
        source, target = self.root / 'src', self.root / 'dst'
        (source / 'd').mkdir(parents=True)
        (target / 'd').mkdir(parents=True)
        (source / 'd' / 'new.txt').write_text('n', encoding='utf-8')
        (target / 'd' / 'old.txt').write_text('o', encoding='utf-8')
        worker = fileops.FileBatchOpWorker('copy', [str(source / 'd')], str(target))
        worker.conflict_actions = {str(source / 'd'): 'overwrite'}
        with patch('send2trash.send2trash', side_effect=self.fake_send2trash):
            worker.run()
        self.assertEqual(sorted(p.name for p in (target / 'd').iterdir()), ['new.txt'])

    def test_newer_only_replaces_when_source_is_newer(self):
        """较新者替换：来源更新才替换，否则跳过。"""
        source, target = self.setup_pair()
        old_time = time.time() - 3600
        os.utime(target / 'a.txt', (old_time, old_time))
        (source / 'b.txt').write_text('new-b', encoding='utf-8')
        (target / 'b.txt').write_text('old-b', encoding='utf-8')
        os.utime(source / 'b.txt', (old_time, old_time))
        sources = [str(source / 'a.txt'), str(source / 'b.txt')]
        worker = fileops.FileBatchOpWorker('copy', sources, str(target))
        worker.conflict_actions = {path: 'newer' for path in sources}
        with patch('send2trash.send2trash', side_effect=self.fake_send2trash):
            worker.run()
        self.assertEqual((target / 'a.txt').read_text(encoding='utf-8'), 'new')
        self.assertEqual((target / 'b.txt').read_text(encoding='utf-8'), 'old-b')
        self.assertEqual((worker.ok_count, worker.skipped_count), (1, 1))

    def test_move_overwrite_and_failed_replace_restores_source(self):
        """移动替换成功时来源消失；旧目标无法移入回收站时来源移回原处，目标保持旧内容。"""
        source, target = self.setup_pair()
        worker = fileops.FileBatchOpWorker('move', [str(source / 'a.txt')], str(target))
        worker.conflict_actions = {str(source / 'a.txt'): 'overwrite'}
        with patch('send2trash.send2trash', side_effect=OSError('locked')):
            worker.run()
        self.assertEqual(worker.fail_count, 1)
        self.assertEqual((source / 'a.txt').read_text(encoding='utf-8'), 'new')
        self.assertEqual((target / 'a.txt').read_text(encoding='utf-8'), 'old')
        self.assertFalse([p for p in target.iterdir() if p.name.startswith('.tabex-')])
        worker = fileops.FileBatchOpWorker('move', [str(source / 'a.txt')], str(target))
        worker.conflict_actions = {str(source / 'a.txt'): 'overwrite'}
        with patch('send2trash.send2trash', side_effect=self.fake_send2trash):
            worker.run()
        self.assertFalse((source / 'a.txt').exists())
        self.assertEqual((target / 'a.txt').read_text(encoding='utf-8'), 'new')
        self.assertEqual(worker.moved, [(str(target / 'a.txt'), str(source / 'a.txt'))])

    def test_overwrite_refuses_replacing_parent_of_source(self):
        """不能用目标自身里的项目去替换目标（会把来源一起送进回收站）。"""
        target = self.root / 'dst'
        (target / 'x').mkdir(parents=True)
        inner = target / 'x' / 'x'
        inner.mkdir()
        worker = fileops.FileBatchOpWorker('copy', [str(inner)], str(target))
        worker.conflict_actions = {str(inner): 'overwrite'}
        with patch('send2trash.send2trash') as trash:
            worker.run()
        trash.assert_not_called()
        self.assertEqual(worker.fail_count, 1)

    def test_dialog_shows_comparison_and_all_choices(self):
        source, target = self.setup_pair()
        dialog = fileops.CopyConflictDialog([str(source / 'a.txt')], str(target))
        self.addCleanup(dialog.deleteLater)
        self.assertEqual(dialog.actions(), {str(source / 'a.txt'): 'rename'})
        for value, _text in fileops.CONFLICT_CHOICES:
            dialog.set_all(value)
            self.assertEqual(set(dialog.actions().values()), {value})
        self.assertEqual(dialog.table.columnCount(), 4)


class PauseThrottleTests(TempDir):
    def test_pause_blocks_progress_and_resume_continues(self):
        source = self.root / 'big.bin'
        source.write_bytes(os.urandom(3 * 1024 * 1024))
        target = self.root / 'out'
        target.mkdir()
        worker = fileops.FileBatchOpWorker('copy', [str(source)], str(target))
        worker.max_bytes_per_s = 1024 * 1024
        worker.pause()
        thread = threading.Thread(target=worker.run)
        thread.start()
        time.sleep(0.6)
        self.assertEqual(worker.bytes_done, 0)
        self.assertTrue(worker.paused)
        worker.max_bytes_per_s = 0
        worker.resume()
        thread.join(15)
        self.assertFalse(thread.is_alive())
        self.assertEqual((target / 'big.bin').read_bytes(), source.read_bytes())
        self.assertGreaterEqual(worker.paused_seconds, 0.5)

    def test_cancel_while_paused_stops_promptly(self):
        source = self.root / 'f.bin'
        source.write_bytes(b'x' * 1024)
        target = self.root / 'out'
        target.mkdir()
        worker = fileops.FileBatchOpWorker('copy', [str(source)], str(target))
        worker.pause()
        thread = threading.Thread(target=worker.run)
        thread.start()
        time.sleep(0.3)
        worker.request_cancel()
        thread.join(5)
        self.assertFalse(thread.is_alive())
        self.assertTrue(worker.cancelled)
        self.assertFalse((target / 'f.bin').exists())

    def test_speed_limit_is_respected(self):
        """限速 2 MB/s 复制 3 MB 至少需要约 1 秒（首个块不计等待）。"""
        source = self.root / 'big.bin'
        source.write_bytes(os.urandom(3 * 1024 * 1024))
        target = self.root / 'out'
        target.mkdir()
        worker = fileops.FileBatchOpWorker('copy', [str(source)], str(target))
        worker.max_bytes_per_s = 2 * 1024 * 1024
        started = time.monotonic()
        worker.run()
        self.assertGreaterEqual(time.monotonic() - started, 1.0)
        self.assertEqual(worker.ok_count, 1)

    def test_service_finishes_and_rebuilds_view_after_panel_is_destroyed(self):
        from PyQt5 import sip
        from tabexplorer.file_task_service import FileTaskService
        from tabexplorer.json_store import JsonFileStore

        service = FileTaskService(max_running=1)
        store = JsonFileStore(self.root / 'tasks.json', dict)
        service.attach_recovery_store(store)
        source, destination = self.root / 'source.txt', self.root / 'target'
        source.write_text('payload', encoding='utf-8')
        destination.mkdir()
        first = service.start_task('copy', [str(source)], str(destination))
        service.start_task('copy', [str(self.root / 'missing.txt')], str(destination))
        records = list(service.records)
        panel = fileops.FileTaskPanel(None, service=service)
        self.assertEqual(panel.table.topLevelItemCount(), 2)
        self.assertIs(first.parent(), service)
        sip.delete(panel)
        deadline = time.monotonic() + 5
        while service.has_running_tasks() and time.monotonic() < deadline:
            self.qt.processEvents()
            time.sleep(0.005)
        self.assertFalse(service.has_running_tasks())
        self.assertEqual(service.item_counts(), (1, 1))
        self.assertTrue(all(record['worker'] is None and 'row' not in record for record in records))
        self.assertIsNotNone(service.journal.latest())
        self.assertEqual((destination / source.name).read_text(encoding='utf-8'), 'payload')
        self.assertEqual([store.read({})[record['id']]['state'] for record in records], ['done', 'incomplete'])
        rebuilt = fileops.FileTaskPanel(None, service=service)
        self.addCleanup(rebuilt.deleteLater)
        rebuilt.select_record(records[1])
        self.assertTrue(rebuilt.retry_button.isEnabled())
        self.assertEqual(rebuilt.table.topLevelItemCount(), 2)

    def test_panel_speed_limit_applies_to_running_workers(self):
        panel = fileops.FileTaskPanel(None)
        self.addCleanup(panel.deleteLater)
        worker = Mock(max_bytes_per_s=0)
        service = panel.service
        service.records = [{'worker': worker}]
        service.changed.disconnect(panel._sync_records)
        try:
            panel.set_speed_limit(5 << 20)
            self.assertEqual(worker.max_bytes_per_s, 5 << 20)
            self.assertEqual(panel.speed_combo.currentData(), 5 << 20)
        finally:
            service.records.clear()

    def test_tab_queues_several_tasks_and_cancel_targets_only_its_own(self):
        """同一标签可排队多个任务；Alt+Q 取消本标签全部任务，不影响其他标签，完成后不再持有标签引用。"""
        from tabexplorer.explorer_tab import FileExplorerTab
        source = self.root / 'a.bin'
        source.write_bytes(b'x' * 1024)
        target = self.root / 'out'
        target.mkdir()
        panel = fileops.FileTaskPanel(None)
        self.addCleanup(panel.deleteLater)
        panel.max_running_tasks = 0
        tab_a = types.SimpleNamespace(_on_file_batch_op_finished=lambda *args: None,
                                      main_window=types.SimpleNamespace(_file_task_service=panel.service))
        tab_a._running_file_tasks = lambda: FileExplorerTab._running_file_tasks(tab_a)
        tab_b = types.SimpleNamespace(_on_file_batch_op_finished=lambda *args: None)
        for tab in (tab_a, tab_a, tab_b):
            panel.start_task('copy', [str(source)], str(target), tab=tab)
        self.assertEqual(len(panel.running_records(tab=tab_a)), 2)
        host = tab_a
        with patch.object(fileops, 'show_toast'), patch('tabexplorer.explorer_tab.show_toast') as toast:
            self.assertTrue(FileExplorerTab.cancel_current_file_batch_op(host))
            toast.assert_called_once()
        self.assertEqual(panel.running_records(tab=tab_a), [])
        self.assertEqual(len(panel.running_records(tab=tab_b)), 1)
        panel.max_running_tasks = 2
        panel.service._start_waiting()
        self.pump_until(lambda: not panel.has_running_tasks())
        self.assertTrue(all(record['tab_ref'] is None for record in panel.records))
        self.assertFalse(FileExplorerTab.cancel_current_file_batch_op(host))


class JournalTests(TempDir):
    def test_copy_entry_undo_recycles_only_unchanged_copies(self):
        journal = undo_journal.UndoJournal()
        a, b = self.root / 'a.txt', self.root / 'b.txt'
        a.write_text('a', encoding='utf-8')
        b.write_text('b', encoding='utf-8')
        entry = journal.record_copy([str(a), str(b)])
        self.assertEqual(undo_journal.plan_undo(entry), ('recycle', [str(a), str(b)], []))
        b.write_text('changed!', encoding='utf-8')
        action, payload, problems = undo_journal.plan_undo(entry)
        self.assertEqual(problems, [str(b)])

    def test_copy_undo_refuses_directory_with_new_nested_content(self):
        path = self.root / 'result'
        (path / 'nested').mkdir(parents=True)
        journal = undo_journal.UndoJournal()
        entry = journal.record_copy([str(path)])
        self.assertEqual(undo_journal.plan_undo(entry)[2], [])
        (path / 'nested' / 'user.txt').write_text('keep me', encoding='utf-8')
        self.assertEqual(undo_journal.plan_undo(entry), ('recycle', [], [str(path)]))

    def test_partial_undo_keeps_only_unfinished_items(self):
        journal = undo_journal.UndoJournal()
        first, second = self.root / 'first', self.root / 'second'
        first.touch()
        second.touch()
        entry = journal.record_copy([str(first), str(second)])
        journal.settle(entry, [str(first)], [])
        self.assertIs(journal.latest(), entry)
        self.assertEqual(undo_journal.plan_undo(entry), ('recycle', [str(second)], []))
        journal.settle(entry, [str(second)], [])
        self.assertIsNone(journal.latest())

    def test_startup_marks_inflight_tasks_as_interrupted_without_replaying(self):
        from tabexplorer.json_store import JsonFileStore
        store = JsonFileStore(self.root / 'tasks.json', dict)
        store.save({'job': {'state': 'running', 'paths': ['example.txt']}})
        panel = fileops.FileTaskPanel(None)
        self.addCleanup(panel.deleteLater)
        panel.attach_recovery_store(store)
        self.assertEqual(store.read({})['job']['state'], 'interrupted')
        self.assertFalse(panel.has_running_tasks())

    def test_move_entry_detects_changes(self):
        journal = undo_journal.UndoJournal()
        new, old = self.root / 'new.txt', self.root / 'old.txt'
        new.write_text('x', encoding='utf-8')
        entry = journal.record_moves([(str(new), str(old))])
        self.assertEqual(undo_journal.plan_undo(entry), ('rename', {str(new): str(old)}, []))
        old.write_text('occupied', encoding='utf-8')
        self.assertEqual(undo_journal.plan_undo(entry)[2], [str(old)])

    def test_limit_and_discard(self):
        journal = undo_journal.UndoJournal(limit=3)
        paths = []
        for index in range(5):
            path = self.root / f'{index}.txt'
            path.write_text('x', encoding='utf-8')
            paths.append(str(path))
            journal.record_create(str(path))
        self.assertEqual(len(journal.entries()), 3)
        journal.discard_paths([paths[-1]])
        self.assertEqual(len(journal.entries()), 2)
        latest = journal.latest()
        journal.mark_undone(latest)
        self.assertEqual(len(journal.entries()), 1)

    def test_panel_records_copy_and_undo_recycles(self):
        """完成的复制任务自动登记；撤销把复制出来的文件移入回收站。"""
        from tabexplorer import mainwindow
        source, target = self.root / 'src', self.root / 'dst'
        source.mkdir()
        target.mkdir()
        (source / 'a.txt').write_text('a', encoding='utf-8')
        panel = fileops.FileTaskPanel(None)
        self.addCleanup(panel.deleteLater)
        panel.start_task('copy', [str(source / 'a.txt')], str(target))
        self.pump_until(lambda: not panel.has_running_tasks())
        entry = panel.journal.latest()
        self.assertEqual(entry.kind, 'copy')
        host = types.SimpleNamespace(get_file_task_service=lambda: panel.service, show_file_tasks=Mock())
        with patch.object(mainwindow, '_confirm_file_preview', return_value=True), \
                patch('send2trash.send2trash', side_effect=self.fake_send2trash):
            mainwindow.MainWindow.undo_last_file_operation(host)
            self.pump_until(lambda: not panel.has_running_tasks())
        self.assertFalse((target / 'a.txt').exists())
        self.assertTrue((source / 'a.txt').exists())
        self.assertIsNone(panel.journal.latest())

    def test_undo_replace_restores_old_target_after_move_back(self):
        """撤销“移动并替换”：先把文件移回原处，再从回收站还原被替换的旧目标。"""
        from tabexplorer import mainwindow
        source, target = self.root / 'src', self.root / 'dst'
        source.mkdir()
        target.mkdir()
        (source / 'a.txt').write_text('new', encoding='utf-8')
        (target / 'a.txt').write_text('old', encoding='utf-8')
        panel = fileops.FileTaskPanel(None)
        self.addCleanup(panel.deleteLater)
        restored = []

        def fake_restore(targets, directories=None):
            for path, _since in targets:
                (Path(path)).write_text('old', encoding='utf-8')
                restored.append(path)
            return list(restored), []

        with patch('send2trash.send2trash', side_effect=self.fake_send2trash):
            panel.start_task('move', [str(source / 'a.txt')], str(target),
                             conflict_actions={str(source / 'a.txt'): 'overwrite'})
            self.pump_until(lambda: not panel.has_running_tasks())
        entry = panel.journal.latest()
        self.assertEqual(len(entry.replaced), 1)
        host = types.SimpleNamespace(get_file_task_service=lambda: panel.service, show_file_tasks=Mock())
        with patch.object(mainwindow, '_confirm_file_preview', return_value=True), \
                patch.object(undo_journal, 'restore_recycled', side_effect=fake_restore):
            mainwindow.MainWindow.undo_last_file_operation(host)
            self.pump_until(lambda: not panel.has_running_tasks())
        self.assertEqual((source / 'a.txt').read_text(encoding='utf-8'), 'new')
        self.assertEqual((target / 'a.txt').read_text(encoding='utf-8'), 'old')
        self.assertEqual(restored, [str(target / 'a.txt')])


class RecycleBinTests(TempDir):
    def write_info(self, directory, name, original, deleted_unix, version=2):
        filetime = int((deleted_unix + 11644473600) * 10_000_000)
        encoded = (original + '\x00').encode('utf-16-le')
        if version == 2:
            data = struct.pack('<qqqi', 2, 5, filetime, len(encoded) // 2) + encoded
        else:
            data = struct.pack('<qqq', 1, 5, filetime) + encoded.ljust(520, b'\x00')
        (directory / f'$I{name}').write_bytes(data)
        (directory / f'$R{name}').write_text('hello', encoding='utf-8')

    def test_parse_and_restore_latest_matching_item(self):
        bin_dir = self.root / 'bin'
        bin_dir.mkdir()
        original = str(self.root / 'docs' / 'note.txt')
        now = time.time()
        self.write_info(bin_dir, 'AAA.txt', original, now - 1000, version=1)
        self.write_info(bin_dir, 'BBB.txt', original, now)
        self.write_info(bin_dir, 'CCC.txt', str(self.root / 'other.txt'), now)
        parsed = undo_journal.parse_recycle_info((bin_dir / '$IBBB.txt').read_bytes())
        self.assertEqual(parsed[0], original)
        self.assertAlmostEqual(parsed[2], now, delta=1)
        found = undo_journal.find_recycled(original, now - 10, [str(bin_dir)])
        self.assertTrue(found[0].endswith('$RBBB.txt'))
        restored, errors = undo_journal.restore_recycled([(original, now - 10)], [str(bin_dir)])
        self.assertEqual((restored, errors), ([original], []))
        self.assertEqual(Path(original).read_text(encoding='utf-8'), 'hello')
        self.assertFalse((bin_dir / '$IBBB.txt').exists())
        restored, errors = undo_journal.restore_recycled([(str(self.root / 'missing.txt'), 0)], [str(bin_dir)])
        self.assertEqual(restored, [])
        self.assertEqual(len(errors), 1)


if __name__ == '__main__':
    unittest.main()
