"""统一撤销记录：复制、移动、重命名、回收、新建、互换文件名都登记为可撤销条目。

条目只保存在内存中（本次运行有效）。撤销前逐项校验文件仍是当时的状态，
任何一项被改动就拒绝整条撤销，避免误删或覆盖用户之后的修改。
回收站还原直接读取 $Recycle.Bin 中的 $I 元数据文件，不依赖 Shell 的本地化动词。
"""

import os
import struct
import threading
import time
import uuid

MAX_ENTRIES = 50

KIND_LABELS = {
    'copy': '复制', 'move': '移动', 'rename': '重命名', 'recycle': '移到回收站',
    'create': '新建', 'swap': '互换文件名',
}


def _norm(path):
    return os.path.normcase(os.path.abspath(path))


def file_identity(path):
    import stat

    def fingerprint(info):
        return (info.st_mode, info.st_dev, info.st_ino, info.st_size,
                info.st_mtime_ns, info.st_ctime_ns)

    def is_directory(info):
        return stat.S_ISDIR(info.st_mode) and not getattr(info, 'st_file_attributes', 0) & 0x400

    try:
        info = os.lstat(path)
        identity = fingerprint(info)
        if not is_directory(info):
            return identity
        pending = [(path, '')]
        contents = []
        while pending:
            folder, prefix = pending.pop()
            with os.scandir(folder) as entries:
                for child in entries:
                    if len(contents) >= 10000:
                        return None
                    relative = os.path.join(prefix, child.name)
                    child_info = child.stat(follow_symlinks=False)
                    contents.append((relative, fingerprint(child_info)))
                    if is_directory(child_info):
                        pending.append((child.path, relative))
        return identity, tuple(sorted(contents))
    except OSError:
        return None


class UndoEntry:
    __slots__ = ('id', 'kind', 'created_at', 'items', 'summary', 'undone', 'replaced', 'restore_before')

    def __init__(self, kind, items, summary='', replaced=()):
        self.id = uuid.uuid4().hex[:12]
        self.kind = kind
        self.created_at = time.time()
        self.items = list(items)
        self.summary = summary
        self.undone = False
        # 被覆盖而移入回收站的原目标 [(路径, 删除时间)]，撤销主操作后从回收站还原
        self.replaced = list(replaced)
        self.restore_before = None

    def label(self):
        from .i18n import tr
        name = tr(KIND_LABELS.get(self.kind, self.kind))
        first = self.items[0] if self.items else None
        target = ''
        if isinstance(first, dict):
            target = first.get('path') or first.get('new') or ''
        more = len(self.items) - 1
        base = os.path.basename(str(target).rstrip('\\/')) or str(target)
        return f'{name} {base}' + (f' (+{more})' if more > 0 else '')


class UndoJournal:
    """线程安全的撤销栈；最新条目在末尾。"""

    def __init__(self, limit=MAX_ENTRIES):
        self._entries = []
        self._limit = limit
        self._lock = threading.Lock()
        self.listeners = []

    def _notify(self):
        for listener in list(self.listeners):
            try:
                listener()
            except Exception:
                pass

    def record(self, kind, items, summary='', replaced=()):
        items = [item for item in items if item]
        if not items and not replaced:
            return None
        entry = UndoEntry(kind, items, summary, replaced)
        with self._lock:
            self._entries.append(entry)
            del self._entries[:-self._limit]
        self._notify()
        return entry

    # 便捷登记 -----------------------------------------------------------
    def record_copy(self, created, replaced=()):
        """created: [目标路径]，登记时采集身份信息。"""
        return self.record('copy', [{'path': path, 'identity': file_identity(path)} for path in created],
                           replaced=replaced)

    def record_moves(self, pairs, kind='move', replaced=()):
        """pairs: [(新路径, 原路径)]。"""
        return self.record(kind, [{'new': new, 'old': old, 'identity': file_identity(new)} for new, old in pairs],
                           replaced=replaced)

    def record_recycle(self, paths, since):
        return self.record('recycle', [{'path': path, 'since': since} for path in paths])

    def record_create(self, path):
        return self.record('create', [{'path': path, 'identity': file_identity(path)}])

    def record_swap(self, first, second):
        return self.record('swap', [{'path': first, 'other': second,
                                     'identity': file_identity(first), 'other_identity': file_identity(second)}])

    def entries(self):
        with self._lock:
            return [entry for entry in self._entries if not entry.undone]

    def latest(self):
        entries = self.entries()
        return entries[-1] if entries else None

    def get(self, entry_id):
        with self._lock:
            return next((entry for entry in self._entries if entry.id == entry_id), None)

    def mark_undone(self, entry):
        entry.undone = True
        with self._lock:
            if entry in self._entries:
                self._entries.remove(entry)
        self._notify()

    def settle(self, entry, completed, restored):
        completed, restored = set(completed), set(restored)
        with self._lock:
            entry.items = [item for item in entry.items if (item.get('new') or item.get('path')) not in completed]
            entry.replaced = [(path, since) for path, since in entry.replaced if path not in restored]
        if not entry.items and not entry.replaced:
            self.mark_undone(entry)
        else:
            self._notify()

    def discard_paths(self, paths):
        """文件被永久删除后，涉及这些路径的条目已无法安全撤销，直接丢弃。"""
        doomed = {_norm(path) for path in paths}
        changed = False
        with self._lock:
            for entry in list(self._entries):
                for item in entry.items:
                    values = [item.get(key) for key in ('path', 'new') if item.get(key)]
                    if any(_norm(value) in doomed for value in values):
                        self._entries.remove(entry)
                        changed = True
                        break
        if changed:
            self._notify()


def plan_undo(entry):
    """校验条目能否撤销。返回 (操作, 参数, 冲突列表)。

    操作：'rename'（参数为 {当前路径: 原路径}）、'recycle'（参数为路径列表）、
    'restore'（参数为 [(原路径, 删除时间)]）、'swap'（参数为两个路径）。"""
    problems = []
    if entry.kind in ('move', 'rename'):
        plan = {}
        for item in entry.items:
            new, old = item['new'], item['old']
            identity = file_identity(new)
            if identity is None:
                problems.append(new)
            elif identity != item.get('identity'):
                problems.append(new)
            elif os.path.lexists(old) and _norm(old) != _norm(new):
                problems.append(old)
            else:
                plan[new] = old
        return 'rename', plan, problems
    if entry.kind in ('copy', 'create'):
        paths = []
        for item in entry.items:
            identity = file_identity(item['path'])
            if identity is None and not os.path.lexists(item['path']):
                continue  # 已不存在，无需撤销
            if identity is None or identity != item.get('identity'):
                problems.append(item['path'])
            else:
                paths.append(item['path'])
        return 'recycle', paths, problems
    if entry.kind == 'recycle':
        targets = []
        for item in entry.items:
            if os.path.lexists(item['path']):
                problems.append(item['path'])
            else:
                targets.append((item['path'], item.get('since', 0)))
        return 'restore', targets, problems
    if entry.kind == 'swap':
        item = entry.items[0]
        paths = [item['path'], item['other']]
        problems = [path for path, key in zip(paths, ('identity', 'other_identity'))
                    if item.get(key) is None or file_identity(path) != item[key]]
        return 'swap', paths, problems
    if not entry.items and entry.replaced:
        return 'recycle', [], []
    return None, None, [entry.kind]


# 回收站还原 ---------------------------------------------------------------

def _current_user_sid():
    try:
        import win32api
        import win32con
        import win32security
        token = win32security.OpenProcessToken(win32api.GetCurrentProcess(), win32con.TOKEN_QUERY)
        try:
            sid = win32security.GetTokenInformation(token, win32security.TokenUser)[0]
            return win32security.ConvertSidToStringSid(sid)
        finally:
            win32api.CloseHandle(token)
    except Exception:
        return None


def parse_recycle_info(data):
    """解析 $I 文件 -> (原路径, 大小, 删除时间 unix 秒)；格式不识别返回 None。"""
    if len(data) < 24:
        return None
    version, size, filetime = struct.unpack_from('<qqq', data, 0)
    if version == 1:
        raw = data[24:24 + 520]
    elif version == 2:
        if len(data) < 28:
            return None
        (length,) = struct.unpack_from('<i', data, 24)
        raw = data[28:28 + max(0, length) * 2]
    else:
        return None
    path = raw.decode('utf-16-le', 'ignore').split('\x00', 1)[0]
    if not path:
        return None
    deleted = filetime / 10_000_000 - 11644473600 if filetime > 0 else 0
    return path, size, deleted


def recycle_bin_dirs(original_paths, sid=None):
    sid = sid or _current_user_sid()
    if not sid:
        return []
    drives = {os.path.splitdrive(os.path.abspath(path))[0].upper() for path in original_paths}
    return [os.path.join(drive + '\\', '$Recycle.Bin', sid) for drive in sorted(drives) if drive]


def find_recycled(original_path, since=0, directories=None, *, before=None):
    """返回最近一次删除该路径（且删除时间不早于 since-5 秒）的 ($R 路径, $I 路径)，找不到返回 None。"""
    wanted = _norm(original_path)
    best = None
    for directory in directories if directories is not None else recycle_bin_dirs([original_path]):
        try:
            names = os.listdir(directory)
        except OSError:
            continue
        for name in names:
            if not name.upper().startswith('$I'):
                continue
            info_path = os.path.join(directory, name)
            try:
                with open(info_path, 'rb') as handle:
                    parsed = parse_recycle_info(handle.read(4096))
            except OSError:
                continue
            if (not parsed or _norm(parsed[0]) != wanted or parsed[2] < since - 5
                    or (before is not None and parsed[2] >= before)):
                continue
            data_path = os.path.join(directory, '$R' + name[2:])
            if os.path.lexists(data_path) and (best is None or parsed[2] > best[0]):
                best = (parsed[2], data_path, info_path)
    return (best[1], best[2]) if best else None


def restore_recycled(targets, directories=None, *, before=None):
    """targets: [(原路径, 删除时间)]。返回 (已还原, 错误列表)。"""
    restored, errors = [], []
    for original, since in targets:
        found = find_recycled(original, since, directories, before=before)
        if found is None:
            errors.append(f'{original}: not found in Recycle Bin')
            continue
        data_path, info_path = found
        try:
            if os.path.lexists(original):
                raise FileExistsError(original)
            parent = os.path.dirname(original)
            if parent:
                os.makedirs(parent, exist_ok=True)
            os.rename(data_path, original)
            try:
                os.remove(info_path)
            except OSError:
                pass
            restored.append(original)
        except OSError as error:
            errors.append(f'{original}: {error}')
    return restored, errors


