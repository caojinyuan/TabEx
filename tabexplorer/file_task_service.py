"""File task lifecycle, independent of the task center widget."""

import uuid
import weakref

from PyQt5.QtCore import QObject, pyqtSignal, pyqtSlot

from .debuglog import _diagnostic_event
from .i18n import tr
from . import search
from .system import format_file_size
from .undo_journal import UndoJournal


class FileTaskService(QObject):
    changed = pyqtSignal()
    finished = pyqtSignal(object)

    def __init__(self, max_running=2, *, parent=None, worker_factory=None):
        super().__init__(parent)
        self.records = []
        self.journal = UndoJournal()
        self.max_running = max_running
        self.max_finished_records = 50
        self.speed_limit = 0
        self._worker_factory = worker_factory
        self._store = None
        self.recovery_rows = {}

    def attach_recovery_store(self, store):
        if self._store is not None:
            return
        self._store = store
        self.recovery_rows = store.read({})
        for entry in self.recovery_rows.values():
            if isinstance(entry, dict) and entry.get('state') in ('queued', 'running'):
                entry['state'] = 'interrupted'
        self._save_recovery_rows()

    def _save_recovery_rows(self):
        if self._store is not None:
            finished = [key for key, value in self.recovery_rows.items()
                        if not isinstance(value, dict) or value.get('state') not in ('queued', 'running')]
            for key in finished[:-50]:
                self.recovery_rows.pop(key, None)
            self._store.save(self.recovery_rows)

    def start_task(self, op_type, paths, destination=None, max_workers=0, tab=None, rename_plan=None,
                   conflict_actions=None, resume_state=None, undo=False, restore_targets=None,
                   restore_after=None, record_undo=True, undo_guard=None):
        factory = self._worker_factory
        if factory is None:
            from .fileops import FileBatchOpWorker
            factory = FileBatchOpWorker
        paths = list(paths)
        worker = factory(op_type, paths, destination, self, max_workers=max_workers, resume_state=resume_state)
        worker.rename_plan = dict(rename_plan or {})
        worker.conflict_actions = dict(conflict_actions or {})
        worker.restore_targets = list(restore_targets or ())
        worker.restore_after = list(restore_after or ())
        worker.undo_guard = undo_guard
        worker.max_bytes_per_s = self.speed_limit
        key = uuid.uuid4().hex
        tab_ref = None
        if tab is not None:
            try:
                tab_ref = weakref.ref(tab)
            except TypeError:
                tab_ref = lambda: tab
            worker.completed.connect(tab._on_file_batch_op_finished)
        record = {'id': key, 'worker': worker, 'op': op_type, 'paths': paths,
                  'destination': destination, 'max_workers': max_workers, 'errors': [],
                  'failed': [], 'done': False, 'completed': False, 'cancelled': False,
                  'rename_plan': worker.rename_plan, 'conflict_actions': worker.conflict_actions,
                  'retry_paths': [], 'resume_state': worker.copy_state, 'started': False,
                  'moved': [], 'undo': bool(undo), 'record_undo': bool(record_undo) and not undo,
                  'tab_ref': tab_ref, 'undo_id': undo_guard[0].id if undo_guard else None}
        if self._store is not None:
            self.recovery_rows[key] = {'operation': op_type, 'destination': destination,
                                       'paths': paths, 'state': 'queued'}
            self._save_recovery_rows()
        self.records.append(record)
        worker.completed.connect(self._task_completed)
        worker.finished.connect(self._thread_finished)
        _diagnostic_event('file_task_start', f'operation={op_type} items={len(paths)}')
        self._start_waiting()
        self.changed.emit()
        return worker

    def start_undo(self, entry, action, payload):
        if any(record.get('undo_id') == entry.id and not record['done'] for record in self.records):
            return None
        options = {'undo': True, 'undo_guard': (entry, action, payload)}
        if action == 'rename':
            return self.start_task('rename', list(payload), rename_plan=payload, restore_after=entry.replaced, **options)
        if action == 'recycle' and payload:
            return self.start_task('delete', payload, restore_after=entry.replaced, **options)
        targets = payload if action == 'restore' else entry.replaced
        return self.start_task('restore', [path for path, _ in targets], restore_targets=targets, **options)

    def _start_waiting(self):
        active = sum(record['started'] and not record['done'] for record in self.records)
        for record in self.records:
            if active >= self.max_running:
                break
            if not record['done'] and not record['started']:
                self._start(record)
                active += 1

    def _start(self, record):
        record['started'] = True
        saved = self.recovery_rows.get(record['id'])
        if saved is not None:
            saved['state'] = 'running'
            self._save_recovery_rows()
        record['worker'].start()

    def _record_for(self, worker):
        return next((entry for entry in self.records if entry['worker'] is worker), None)

    @pyqtSlot(str, int, int, list)
    def _task_completed(self, op_type, ok_count, fail_count, errors):
        worker = self.sender()
        record = self._record_for(worker)
        if record is None:
            return
        search._search_cache.clear()
        _diagnostic_event('file_task_complete', f'operation={op_type} ok={ok_count} failed={fail_count}')
        record.update(errors=list(errors), ok_count=ok_count, fail_count=fail_count,
                      failed=list(worker.failed_paths), retry_paths=list(worker.retry_paths),
                      moved=[] if record['undo'] else list(worker.moved), completed=True, cancelled=worker.cancelled)
        self._journal_task(record, worker)
        if worker.undo_guard:
            entry, action, payload = worker.undo_guard
            completed = set(worker._completed_sources)
            restored = set(getattr(worker, 'restored_after', ()))
            if action == 'recycle':
                completed.update(item['path'] for item in entry.items if item['path'] not in payload)
                if not payload:
                    restored.update(completed)
            self.journal.settle(entry, completed, restored)
            record['retry_paths'] = []
        state = ('已取消' if worker.cancelled else ('部分失败' if ok_count else '失败')
                 if fail_count or errors else '全部成功')
        summary = tr('{}：成功 {} 项，失败 {} 项').format(tr(state), ok_count, fail_count)
        if worker.skipped_count:
            summary += tr('，跳过 {} 项').format(worker.skipped_count)
        if getattr(worker, 'reboot_paths', None):
            summary += tr('，{} 个被占用的项目将在重启后删除').format(len(worker.reboot_paths))
        record.update(summary=summary, result_state=state,
                      final_progress=format_file_size(worker.bytes_done) if op_type == 'copy' else str(worker.done_units))
        saved = self.recovery_rows.get(record['id'])
        if saved is not None:
            saved.update(state='incomplete' if errors or fail_count or worker.cancelled else 'done',
                         summary=summary, remaining=list(worker.retry_paths),
                         completed=sorted(worker._completed_sources), replaced=[path for path, _ in worker.replaced])
            self._save_recovery_rows()
        self.changed.emit()

    @pyqtSlot()
    def _thread_finished(self):
        worker = self.sender()
        record = self._record_for(worker)
        if record is not None:
            record.update(done=True, worker=None, tab_ref=None)
            finished = [entry for entry in self.records if entry['done'] and entry is not record]
            for old in finished[:max(0, len(finished) + 1 - self.max_finished_records)]:
                self.records.remove(old)
        worker.deleteLater()
        self._start_waiting()
        self.changed.emit()
        if record is not None:
            self.finished.emit(record)

    def _journal_task(self, record, worker):
        op = record['op']
        if op in ('permanent_delete', 'force_delete'):
            self.journal.discard_paths(list(worker._completed_sources))
            return
        if not record['record_undo']:
            return
        entry = None
        replaced = list(worker.replaced)
        if op == 'copy':
            entry = self.journal.record_copy(list(worker.created), replaced=replaced)
        elif op in ('move', 'rename'):
            entry = self.journal.record_moves(list(worker.moved), kind=op, replaced=replaced)
        elif op in ('delete', 'shell_delete') and worker.recycled:
            entry = self.journal.record('recycle', [{'path': path, 'since': since}
                                                    for path, since in worker.recycled])
        record['undo_entry'] = entry.id if entry is not None else None

    def has_running_tasks(self):
        return any(not record['done'] for record in self.records)

    def running_records(self, tab=None):
        return [entry for entry in self.records if entry['worker'] is not None and not entry['completed']
                and not entry['worker']._cancel_requested
                and (tab is None or (entry.get('tab_ref') is not None and entry['tab_ref']() is tab))]

    def cancel_records(self, records):
        changed = False
        for record in list(records):
            worker = record.get('worker')
            if worker is None or record['completed'] or worker._cancel_requested:
                continue
            worker.request_cancel()
            if not record['started']:
                self._start(record)
            changed = True
        if changed:
            self.changed.emit()
        return changed

    def pause_records(self, records, paused):
        for record in records:
            worker = record.get('worker')
            if worker is not None and not record['completed'] and not worker._cancel_requested:
                (worker.pause if paused else worker.resume)()
        self.changed.emit()

    def retry(self, record):
        remaining = record['retry_paths']
        if not record['done'] or not remaining:
            return None
        return self.start_task(record['op'], remaining, record['destination'], record['max_workers'],
                               rename_plan=record['rename_plan'], conflict_actions=record['conflict_actions'],
                               resume_state=record['resume_state'])

    def clear_completed(self):
        self.records[:] = [record for record in self.records if not record['done']]
        self.changed.emit()

    def set_speed_limit(self, bytes_per_s):
        self.speed_limit = max(0, int(bytes_per_s or 0))
        for record in self.records:
            if record['worker'] is not None:
                record['worker'].max_bytes_per_s = self.speed_limit
        self.changed.emit()

    def counts(self):
        running = sum(not record['done'] for record in self.records)
        failed = sum(bool(record['failed'] or record['errors']) and not record.get('cancelled', False)
                     for record in self.records)
        return running, failed

    def item_counts(self):
        return (sum(record.get('ok_count', 0) for record in self.records),
                sum(record.get('fail_count', 0) for record in self.records))
