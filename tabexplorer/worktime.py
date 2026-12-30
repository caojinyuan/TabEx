"""工时记录的规则、数据与后台进程控制；不依赖 Qt，更新程序和打包脚本也会使用。

每个工作日只保存“最早一次使用”和“最后一次使用”两个时刻，写入时取最小 / 最大值，
因此当天重启、关机或重复解锁都不会改变首次时间。所有时刻固定为北京时间（UTC+8），与系统时区无关。
"""

from contextlib import contextmanager
from dataclasses import dataclass
from datetime import date, datetime, time as clock_time, timedelta, timezone
import csv
import hashlib
import io
import os
import subprocess
import sys
import time

from . import worktime_holidays
from .json_store import JsonFileStore, atomic_write_bytes
from .paths import get_app_base_dir, get_app_config_path, get_app_data_path

BEIJING = timezone(timedelta(hours=8), 'UTC+8')
DAY_START_HOUR = 3  # 每天 03:00 起算新的工作日，之前仍属前一天，加班过零点不会被当成第二天到岗
OVERTIME_LIMIT_HOUR = 8  # 03:00 后仍在连续使用的，最晚到 08:00 都算前一天加班
CONTINUOUS_GAP = timedelta(minutes=30)  # 与前一天最后一次使用相隔不超过这个时长算连续

DATA_FILE = 'worktime.json'
AGENT_ARGUMENT = '--worktime-agent'
STARTUP_SHORTCUT = 'TabEx WorkTime.lnk'
DEFAULT_RULES = {
    'work_minutes': 480,
    'lunch_start': '12:00',
    'lunch_minutes': 30,
    'core_start': '09:30',
    'core_end': '16:00',
    'notify': True,
    'check': True,
}
WORK_RULE_KEYS = ('work_minutes', 'lunch_start', 'lunch_minutes', 'core_start', 'core_end')  # 按生效日期区分的规则


ACTIVE, DONE, SHORT, CORE, WEEKEND, INCOMPLETE = 'active', 'done', 'short', 'core', 'weekend', 'incomplete'
OFF, HOLIDAY, ABSENT = 'off', 'holiday', 'absent'  # 个人休假；法定节假日；工作日全天没有记录
WORK = 'work'  # 当天类型：上班；其余类型为 OFF、HOLIDAY、WEEKEND
LEAVE_UNIT = 60  # 请假以 1 小时为单位，不足按 1 小时算
LEAVE_PROMPT_MINUTES = 5


def beijing_now():
    return datetime.now(BEIJING).replace(microsecond=0)


def work_date(moment):
    return (moment.astimezone(BEIJING) - timedelta(hours=DAY_START_HOUR)).date()


def at(day, text):
    """某个工作日的 HH:MM；03:00 之前的时刻属于次日凌晨。"""
    value = clock_time.fromisoformat(text)
    offset = 1 if value.hour < DAY_START_HOUR else 0
    return datetime.combine(day + timedelta(days=offset), value, BEIJING)


def _minute(moment):
    return moment.replace(second=0, microsecond=0)


def _parse(text):
    try:
        moment = datetime.fromisoformat(text)
    except (TypeError, ValueError):
        return None
    return moment.astimezone(BEIJING) if moment.tzinfo else moment.replace(tzinfo=BEIJING)


def normalize_rules(value):
    rules = dict(DEFAULT_RULES)
    if not isinstance(value, dict):
        return rules
    for key, low, high in (('work_minutes', 30, 960), ('lunch_minutes', 0, 240)):
        number = value.get(key)
        if isinstance(number, int) and not isinstance(number, bool) and low <= number <= high:
            rules[key] = number
    try:
        start, end = (clock_time.fromisoformat(value[key]).strftime('%H:%M') for key in ('core_start', 'core_end'))
        if start < end:
            rules['core_start'], rules['core_end'] = start, end
    except (KeyError, TypeError, ValueError):
        pass
    try:
        rules['lunch_start'] = clock_time.fromisoformat(value['lunch_start']).strftime('%H:%M')
    except (KeyError, TypeError, ValueError):
        pass
    for key in ('notify', 'check'):
        rules[key] = bool(value.get(key, True))
    return rules


def normalize_history(value):
    """规则变更记录 [{from: 生效日期, rules: 工时规则}]，按日期排序，同一天只保留最后一条。"""
    items = {}
    for item in value if isinstance(value, list) else ():
        if not isinstance(item, dict):
            continue
        try:
            start = date.fromisoformat(item.get('from')).isoformat()
        except (TypeError, ValueError):
            continue
        rules = normalize_rules(item.get('rules'))
        items[start] = {key: rules[key] for key in WORK_RULE_KEYS}
    return [{'from': start, 'rules': items[start]} for start in sorted(items)]



def normalize_url(text):
    """考勤系统网址；只接受 http / https，省略协议时按 http 处理。无效时返回空字符串。"""
    from urllib.parse import urlsplit
    text = text.strip() if isinstance(text, str) else ''
    if not text:
        return ''
    if '://' not in text:
        text = 'http://' + text
    try:
        parts = urlsplit(text)
        parts.port  # 端口无效时抛出 ValueError
        return text if parts.scheme.lower() in ('http', 'https') and parts.hostname and ' ' not in text else ''
    except ValueError:
        return ''


def normalize_export(value):
    """自动保存设置；folder 为空表示默认的 TabEx_config\\工时记录。"""
    value = value if isinstance(value, dict) else {}
    folder = value.get('folder')
    return {'html': bool(value.get('html', True)), 'txt': bool(value.get('txt', True)),
            'folder': folder if isinstance(folder, str) and os.path.isabs(folder) else ''}


def net_minutes(start, end, day, rules):
    """两个时刻之间的分钟数，扣除其中实际经过的午休。"""
    if end <= start:
        return 0
    lunch_start = at(day, rules['lunch_start'])
    lunch_end = lunch_start + timedelta(minutes=rules['lunch_minutes'])
    lunch = max(timedelta(), min(end, lunch_end) - max(start, lunch_start))
    return int((end - start - lunch).total_seconds() // 60)


def leave_time(first, day, rules, taken=0):
    """满足工时与核心时间的最早下班时刻；午休开始后才到岗的，只补剩余的午休。

    taken 为当天已请假的分钟数，可抵扣工时，也可抵扣核心时间内的缺勤。"""
    lunch_start = at(day, rules['lunch_start'])
    lunch_end = lunch_start + timedelta(minutes=rules['lunch_minutes'])
    work = max(0, rules['work_minutes'] - taken)
    leave = first + timedelta(minutes=work)
    if work and leave > lunch_start and first < lunch_end:
        leave += lunch_end - max(first, lunch_start)
    core_start, core_end = at(day, rules['core_start']), at(day, rules['core_end'])
    spare = taken - net_minutes(core_start, min(first, core_end), day, rules)
    core_leave = core_end if not taken or spare < 0 else _earliest_core_leave(day, rules, spare)
    return max(leave, core_leave, first)


def _earliest_core_leave(day, rules, spare):
    """核心时间内最早可离开的时刻：此后到核心时间结束的缺勤（不含午休）不超过 spare 分钟。"""
    core_start, core_end = at(day, rules['core_start']), at(day, rules['core_end'])
    low, high = 0, int((core_end - core_start).total_seconds() // 60)
    while low < high:
        middle = (low + high) // 2
        if net_minutes(core_start + timedelta(minutes=middle), core_end, day, rules) <= spare:
            high = middle
        else:
            low = middle + 1
    return core_start + timedelta(minutes=low)


def _core_gaps(day, rules, start, end, taken):
    """仅能从首末记录判断首尾缺勤。无请假起止时刻时，按时间顺序抵扣，跳过午休。"""
    first, last = at(day, rules['core_start']), at(day, rules['core_end'])
    lunch = at(day, rules['lunch_start'])
    resume = lunch + timedelta(minutes=rules['lunch_minutes'])
    gaps = []
    for left, right in ((first, min(start, last)), (max(end, first), last)):
        for a, b in ((left, min(right, lunch)), (max(left, resume), right)):
            if a >= b:
                continue
            skip = min(taken, int((b - a).total_seconds() // 60))
            taken -= skip
            a += timedelta(minutes=skip)
            if a < b:
                gaps.append((a, b))
    return tuple(gaps)


@dataclass(frozen=True)
class DayRecord:
    """某个工作日的有效记录：手动修正优先于自动记录。计算统一精确到分钟，与界面显示一致。"""

    day: date
    first: datetime
    last: datetime
    leave_at: datetime
    worked_minutes: int
    required_minutes: int
    late_minutes: int  # 晚于核心时间开始
    early_minutes: int  # 早于可下班时间离开
    missing_minutes: int  # 实际缺勤：工时缺口与核心时间缺勤取较大者，扣除已请假，均不含午休
    leave_minutes: int  # 还需请假：实际缺勤按请假单位向上取整，不超过一整天
    taken_minutes: int  # 已请假
    manual: bool
    note: str
    type: str
    fixed_end: bool
    gaps: tuple[tuple[datetime, datetime], ...]

    @property
    def workday(self):
        return self.type == WORK

    def ongoing(self, now):
        return self.day == work_date(now) and not self.fixed_end

    def core_gaps(self, now):
        if not self.workday or (not self.ongoing(now) and self.last <= self.first):
            return ()
        if self.ongoing(now):
            return tuple((a, b) for a, b in self.gaps if b <= self.first)
        return self.gaps

    def minutes_at(self, now, rules):
        return net_minutes(_minute(self.first), _minute(now), self.day, rules) if self.ongoing(now) else self.worked_minutes

    def status(self, now):
        if not self.workday:
            return self.type
        if self.ongoing(now):
            if self.core_gaps(now):
                return CORE
            return DONE if _minute(now) >= self.leave_at else ACTIVE
        if self.last <= self.first:
            return INCOMPLETE
        if self.worked_minutes + self.taken_minutes < self.required_minutes:
            return SHORT
        return CORE if self.missing_minutes else DONE


@dataclass(frozen=True)
class Issue:
    """需要处理的一天；record 为 None 表示全天没有记录，leave_minutes 为 None 表示无法判断。"""

    day: date
    record: DayRecord
    leave_minutes: int
    handled: bool


def day_type(day, kind, holiday):
    """当天类型：手动设置优先，其次是节假日安排，最后按星期。"""
    if kind:
        return kind
    if holiday is not None:
        return HOLIDAY if holiday.off else WORK
    return WORK if day.weekday() < 5 else WEEKEND


def round_leave(minutes, work_minutes):
    if minutes < LEAVE_PROMPT_MINUTES:
        return 0
    return min(work_minutes, -(-minutes // LEAVE_UNIT) * LEAVE_UNIT)


LEAVE_TYPES = ('annual', 'sick', 'compensatory', 'personal', 'other')  # 年假、病假、调休、事假、其他


def entry_leave_type(entry):
    """当天请假的类型；未设置或无法识别时为“其他”。"""
    value = entry.get('leave_type') if isinstance(entry, dict) else None
    return value if value in LEAVE_TYPES else 'other'


def entry_leave(entry, rules):
    """当天已请假的分钟数，不超过一整天的工时。"""
    if isinstance(entry, dict) and entry.get('full_day'):
        return rules['work_minutes']
    value = entry.get('leave') if isinstance(entry, dict) else None
    if not isinstance(value, int) or isinstance(value, bool) or value <= 0:
        return 0
    return min(value, rules['work_minutes'])


def build_record(day, entry, rules, holiday=None):
    """从保存的条目生成 DayRecord；没有可用的首次时间时返回 None。"""
    if not isinstance(entry, dict):
        return None
    manual_first, manual_last = _parse(entry.get('manual_first')), _parse(entry.get('manual_last'))
    first = manual_first or _parse(entry.get('first'))
    if first is None:
        return None
    last = max(manual_last or _parse(entry.get('last')) or first, first)
    start, end = _minute(first), _minute(last)
    core_start = at(day, rules['core_start'])
    taken = entry_leave(entry, rules)
    kind = day_type(day, entry_kind(entry), holiday)
    if kind == OFF or (kind == WORK and taken == rules['work_minutes']):
        return None
    leave_at = leave_time(start, day, rules, taken)
    worked = net_minutes(start, end, day, rules)
    gaps = _core_gaps(day, rules, start, end, taken)
    missed_core = sum(int((b - a).total_seconds() // 60) for a, b in gaps)
    missing = min(rules['work_minutes'] - taken, max(rules['work_minutes'] - worked - taken, missed_core, 0))
    return DayRecord(
        day=day, first=first, last=last, leave_at=leave_at,
        worked_minutes=worked,
        required_minutes=rules['work_minutes'],
        late_minutes=max(0, int((start - core_start).total_seconds() // 60)),
        early_minutes=max(0, int((leave_at - end).total_seconds() // 60)),
        missing_minutes=missing,
        leave_minutes=round_leave(missing, rules['work_minutes']),
        taken_minutes=taken,
        manual=bool(manual_first or manual_last),
        note=entry.get('note') if isinstance(entry.get('note'), str) else '',
        type=kind, fixed_end=manual_last is not None, gaps=gaps,
    )


def entry_kind(entry):
    kind = entry.get('kind') if isinstance(entry, dict) else ''
    return kind if kind in (WORK, OFF) else ''


class WorkTimeData:
    """worktime.json 的内容。"""

    def __init__(self, raw=None, holidays=None):
        self.holidays = holidays or worktime_holidays.HolidayCalendar()
        raw = raw if isinstance(raw, dict) else {}
        self.raw = raw
        self._since = None  # since() 的缓存，条目变化时清除
        raw.setdefault('version', 1)
        if not isinstance(raw.get('days'), dict):
            raw['days'] = {}
        raw['enabled'] = bool(raw.get('enabled', False))
        raw['rules'] = normalize_rules(raw.get('rules'))
        raw['rule_history'] = normalize_history(raw.get('rule_history'))
        raw['export'] = normalize_export(raw.get('export'))
        raw['attendance_url'] = normalize_url(raw.get('attendance_url'))

    @property
    def attendance_url(self):
        return self.raw['attendance_url']

    @property
    def export(self):
        return self.raw['export']

    @property
    def enabled(self):
        return self.raw['enabled']

    @property
    def rules(self):
        """最新的规则；计算某一天时用 rules_for()。"""
        return self.raw['rules']

    def rules_for(self, day):
        """某天适用的规则：修改规则只影响生效日期之后，历史记录保持原来的结果。"""
        key = day.isoformat()
        for item in reversed(self.raw['rule_history']):
            if item['from'] <= key:
                return {**self.raw['rules'], **item['rules']}
        return self.raw['rules']

    def set_rules(self, rules, start):
        """保存新规则，从 start 起生效；start 及之后已有的变更被替换。"""
        rules = normalize_rules(rules)
        work = {key: rules[key] for key in WORK_RULE_KEYS}
        history = self.raw['rule_history']
        old = {key: self.raw['rules'][key] for key in WORK_RULE_KEYS}
        if not history and old != work:
            history.append({'from': date.min.isoformat(), 'rules': old})
        key = start.isoformat()
        history[:] = [item for item in history if item['from'] < key]
        if history and history[-1]['rules'] != work:
            history.append({'from': key, 'rules': work})
        self.raw['rules'] = rules

    def leave(self, day):
        """当天已请假的分钟数。"""
        return entry_leave(self.raw['days'].get(day.isoformat()), self.rules_for(day))

    def leave_type(self, day):
        return entry_leave_type(self.raw['days'].get(day.isoformat()))

    def full_day(self, day):
        return self.day_type(day) == WORK and self.leave(day) == self.rules_for(day)['work_minutes']

    def set_leave(self, day, minutes, leave_type):
        full = minutes >= self.rules_for(day)['work_minutes']
        self.mark([day], leave=minutes, full_day=full, handled=False,
                  leave_type=leave_type if minutes and leave_type in LEAVE_TYPES and leave_type != 'other' else '')

    def leave_by_type(self, days):
        """这些工作日按类型统计的已请假分钟数 {类型: 分钟}，只含有请假的类型。"""
        totals = {}
        for day in days:
            minutes = self.leave(day) if self.day_type(day) == WORK else 0
            if minutes:
                kind = self.leave_type(day)
                totals[kind] = totals.get(kind, 0) + minutes
        return {kind: totals[kind] for kind in LEAVE_TYPES if kind in totals}

    def _days(self):
        """(日期, 条目)，忽略无法识别的内容。"""
        for key, entry in self.raw['days'].items():
            try:
                day = date.fromisoformat(key)
            except ValueError:
                continue
            if isinstance(entry, dict):
                yield day, entry

    def since(self):
        """自动记录开始的日期；更早的日期没有记录不代表缺勤。"""
        if self._since is None:
            self._since = min((day for day, entry in self._days() if _parse(entry.get('first'))), default=None)
        return self._since

    def earliest_day(self):
        """最早一个有内容的日期（含补记）。"""
        return min((day for day, _entry in self._days()), default=None)

    def kind(self, day):
        """手动设置的类型（WORK / OFF），未设置时为空字符串。"""
        return entry_kind(self.raw['days'].get(day.isoformat()))

    def day_type(self, day):
        return day_type(day, self.kind(day), self.holidays.get(day))

    def handled(self, day):
        entry = self.raw['days'].get(day.isoformat())
        return isinstance(entry, dict) and bool(entry.get('handled'))

    def day_status(self, day, now):
        """某天的状态；没有可显示的内容时返回空字符串（未来、周末未使用、开始记录之前）。"""
        record = self.record(day)
        if record is not None:
            return record.status(now)
        type_, since = self.day_type(day), self.since()
        if type_ == OFF or self.full_day(day):
            return OFF
        if since is None or day < since:
            return ''
        if type_ == HOLIDAY:
            return HOLIDAY
        return ABSENT if type_ == WORK and day < work_date(now) else ''

    def issues(self, start, now, include_handled=False):
        """从 start 到昨天需要处理的日期：工时不足、迟到早退、缺少离开时间和全天没有记录。"""
        since, today = self.since(), work_date(now)
        found = []
        day = max(start, since) if since is not None else today
        while day < today:
            record, handled = self.record(day), self.handled(day)
            status = self.day_status(day, now)
            if status in (SHORT, CORE, INCOMPLETE, ABSENT) and (include_handled or not handled):
                leave = (self.rules_for(day)['work_minutes'] - self.leave(day) if record is None
                         else None if status == INCOMPLETE else record.leave_minutes)
                found.append(Issue(day, record, leave, handled))
            day += timedelta(days=1)
        return found

    def pending_issues(self, now):
        """上月 1 日以来尚未处理的日期；包含上月，月初才能提醒到上月最后几天。

        很久没有检查（例如长假）时，从上次检查的日期起，中间的日期不会漏掉。"""
        start = (work_date(now).replace(day=1) - timedelta(days=1)).replace(day=1)
        try:
            start = min(start, date.fromisoformat(self.raw.get('checked')))
        except (TypeError, ValueError):
            pass
        return self.issues(start, now)

    def group_issues(self, issues):
        """把中间没有出勤的连续缺勤日合并为一组，跨周末和节假日也算连续。"""
        groups = []
        for issue in issues:
            last = groups[-1][-1] if groups else None
            joined = last is not None and last.record is None and issue.record is None
            if joined:
                day = last.day + timedelta(days=1)
                while day < issue.day and joined:
                    joined = self.day_type(day) != WORK
                    day += timedelta(days=1)
            if joined:
                groups[-1].append(issue)
            else:
                groups.append([issue])
        return groups

    def mark(self, days, **values):
        """设置某些日期的 kind / handled；空值表示清除。"""
        for day in days:
            entry = self._entry(day)
            for key, value in values.items():
                if value:
                    entry[key] = value
                else:
                    entry.pop(key, None)
            if not entry:
                del self.raw['days'][day.isoformat()]

    def record(self, day):
        return build_record(day, self.raw['days'].get(day.isoformat()), self.rules_for(day), self.holidays.get(day))

    def month(self, year, month):
        """该月全部记录，新的在前。"""
        records = [self.record(day) for day, _entry in sorted(self._days(), key=lambda item: item[0], reverse=True)
                   if (day.year, day.month) == (year, month)]
        return [record for record in records if record is not None]

    def _entry(self, day):
        key = day.isoformat()
        self._since = None
        if not isinstance(self.raw['days'].get(key), dict):
            self.raw['days'][key] = {}
        return self.raw['days'][key]

    def owner(self, moment):
        """使用时刻所属的工作日：03:00 后仍与前一天连续使用的，算前一天加班，不算第二天到岗。"""
        day = work_date(moment)
        local = moment.astimezone(BEIJING)
        if local.date() == day and local.hour < OVERTIME_LIMIT_HOUR:
            entry = self.raw['days'].get((day - timedelta(days=1)).isoformat())
            last = _parse(entry.get('last')) if isinstance(entry, dict) and not entry.get('manual_last') else None
            if last is not None and timedelta() <= moment - last <= CONTINUOUS_GAP:
                return day - timedelta(days=1)
        return day

    def observe(self, moment):
        """合并一次使用时刻；返回是否有变化。"""
        entry = self._entry(self.owner(moment))
        if _parse(entry.get('manual_last')) is not None:
            return False
        first, last = _parse(entry.get('first')), _parse(entry.get('last'))
        changed = False
        if first is None or moment < first:
            entry['first'], changed = moment.isoformat(), True
        if last is None or moment > last:
            entry['last'], changed = moment.isoformat(), True
        return changed

    def edit(self, day, first=None, last=None, note='', kind='', leave=0, leave_type=''):
        """保存手动修正；传 None 表示沿用自动记录。自动记录始终保留，可随时恢复。

        leave 为已请假分钟数，leave_type 为请假类型（LEAVE_TYPES）。"""
        entry = self._entry(day)
        for key, value in (('manual_first', first), ('manual_last', last)):
            if value is None:
                entry.pop(key, None)
            else:
                entry[key] = value.isoformat()
        self.mark([day], note=note, kind=kind)
        self.set_leave(day, leave, leave_type)

    def finish_today(self, now):
        day = work_date(now)
        record = self.record(day)
        if record is None or record.fixed_end or now < record.first:
            from .i18n import tr
            raise ValueError(tr('记录已变化，请刷新后重试。'))
        self.mark([day], manual_last=now.isoformat(), handled=False)

    def manual(self, day):
        """(首次, 最后) 手动修正。"""
        entry = self.raw['days'].get(day.isoformat())
        entry = entry if isinstance(entry, dict) else {}
        return _parse(entry.get('manual_first')), _parse(entry.get('manual_last'))

    def automatic(self, day):
        """(首次, 最后) 自动记录，忽略手动修正。"""
        entry = self.raw['days'].get(day.isoformat())
        entry = entry if isinstance(entry, dict) else {}
        return _parse(entry.get('first')), _parse(entry.get('last'))


def summarize(records, now):
    """月度汇总；周末、节假日、休假与进行中的今天不计入达标判断。"""
    finished = [record for record in records if not record.ongoing(now) and record.status(now) in (DONE, SHORT, CORE)]
    extra = [record for record in records if not record.ongoing(now) and not record.workday]
    workday_extra = sum(max(0, r.worked_minutes - r.required_minutes) for r in finished)
    rest_extra = sum(r.worked_minutes for r in extra)
    return {
        'days': len(records),
        'average_minutes': round(sum(r.worked_minutes for r in finished) / len(finished)) if finished else None,
        'short': sum(r.status(now) == SHORT for r in finished),
        'core': sum(r.status(now) == CORE for r in finished),
        'done': sum(r.status(now) == DONE for r in finished),
        'total_minutes': sum(r.worked_minutes for r in finished + extra),
        'extra_minutes': workday_extra + rest_extra,
        'workday_extra_minutes': workday_extra,  # 工作日超出标准工时的部分
        'rest_extra_minutes': rest_extra,  # 周末、节假日、休假日上班的全部工时
    }


def export_csv(path, rows, headers):
    buffer = io.StringIO(newline='')
    writer = csv.writer(buffer)
    writer.writerow(headers)
    for row in rows:
        # 防止表格软件把备注等内容当作公式执行
        writer.writerow(["'" + text if text.startswith(('=', '+', '-', '@')) else text for text in row])
    atomic_write_bytes(path, buffer.getvalue().encode('utf-8-sig'))


class WorkTimeStore:
    """后台记录进程与主程序共用同一文件，读写都在跨进程文件锁内完成。"""

    def __init__(self, path=None):
        self.path = path or get_app_config_path(DATA_FILE)
        self.holiday_path = os.path.join(os.path.dirname(self.path), worktime_holidays.FILE_NAME)

    def report_lock(self):
        """生成报表文件用的锁，与记录文件的锁分开；多个进程同时生成时依次进行。"""
        return self._locked(timeout=30.0, suffix='.report.lock')

    @contextmanager
    def _locked(self, timeout=3.0, suffix='.lock'):
        import msvcrt
        descriptor = os.open(self.path + suffix, os.O_RDWR | os.O_CREAT)
        try:
            deadline = time.monotonic() + timeout
            while True:
                try:
                    msvcrt.locking(descriptor, msvcrt.LK_NBLCK, 1)
                    break
                except OSError:
                    if time.monotonic() >= deadline:
                        raise TimeoutError(f'{self.path} is locked by another process') from None
                    time.sleep(0.02)
            try:
                yield
            finally:
                os.lseek(descriptor, 0, os.SEEK_SET)
                msvcrt.locking(descriptor, msvcrt.LK_UNLCK, 1)
        finally:
            os.close(descriptor)

    def _read(self):
        # 安全软件或同步工具可能短暂占用文件；读不到时必须报错，不能当作空记录覆盖。
        for attempt in range(5):
            store = JsonFileStore(self.path, dict)
            data = store.read({})
            if not store.write_blocked:
                return store, WorkTimeData(data, worktime_holidays.load(self.holiday_path))
            time.sleep(0.05 * (attempt + 1))
        raise OSError(store.last_error)

    def load(self):
        return self.inspect(lambda data: data)

    def inspect(self, action):
        """在锁内读取并执行 action(data)；不保存。"""
        with self._locked():
            return action(self._read()[1])

    def update(self, change):
        """在锁内读取、修改并保存；返回保存后的数据，失败时抛出 OSError。"""
        with self._locked():
            store, data = self._read()
            if change(data) is False:
                return data
            for attempt in range(5):
                if store.save(data.raw):
                    return data
                time.sleep(0.05 * (attempt + 1))
            raise OSError(store.last_error)

    def observe(self, moments):
        moments = sorted(moments)  # 按时间先后合并，凌晨加班才能逐条接续前一天
        return self.update(lambda data: any([data.observe(moment) for moment in moments]))

    def signature(self):
        """记录和节假日文件的变化标记，用于低成本轮询；没有记录文件时为 None。"""
        try:
            info = os.stat(self.path)
        except OSError:
            return None
        try:
            holidays = os.stat(self.holiday_path).st_mtime_ns
        except OSError:
            holidays = 0
        return info.st_mtime_ns, info.st_size, holidays


def earliest_logon_today(now):
    """从 Windows 系统日志读取当前用户今天最早的登录时刻；没有或无法读取时返回 None。

    启动项通常比登录晚几十秒，当天首次启用记录时也需要它找回上午的登录时间。"""
    try:
        import re
        import win32api
        import win32con
        import win32evtlog
        import win32security
        token = win32security.OpenProcessToken(win32api.GetCurrentProcess(), win32con.TOKEN_QUERY)
        sid = win32security.ConvertSidToStringSid(
            win32security.GetTokenInformation(token, win32security.TokenUser)[0])
        query = ("*[System[Provider[@Name='Microsoft-Windows-Winlogon'] and EventID=7001 and "
                 "TimeCreated[timediff(@SystemTime) <= 86400000]]]")
        results = win32evtlog.EvtQuery('System', win32evtlog.EvtQueryChannelPath, query)
        earliest = None
        while True:
            events = win32evtlog.EvtNext(results, 32)
            if not events:
                return earliest
            for event in events:
                xml = win32evtlog.EvtRender(event, win32evtlog.EvtRenderEventXml)
                match = re.search(r"SystemTime=['\"](\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d)", xml)
                if match is None or f'>{sid}<' not in xml:
                    continue
                moment = datetime.fromisoformat(match.group(1)).replace(tzinfo=timezone.utc).astimezone(BEIJING)
                if work_date(moment) == work_date(now) and moment <= now and (earliest is None or moment < earliest):
                    earliest = moment
    except Exception as error:
        from .debuglog import debug_print
        debug_print(f'[WorkTime] logon history unavailable: {error}')
        return None


# ==================== 后台记录进程 ====================

def agent_title(base=None):
    """后台进程隐藏窗口的标题，按数据目录区分，供查找和通知。"""
    identity = os.path.normcase(os.path.realpath(base or get_app_data_path()))
    return 'TabExWorkTimeAgent-' + hashlib.sha256(identity.encode('utf-8')).hexdigest()[:16]


def _user32():
    import ctypes
    from ctypes import wintypes
    user32 = ctypes.WinDLL('user32', use_last_error=True)
    user32.FindWindowW.argtypes = (wintypes.LPCWSTR, wintypes.LPCWSTR)
    user32.FindWindowW.restype = wintypes.HWND
    user32.PostMessageW.argtypes = (wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)
    user32.GetWindowThreadProcessId.argtypes = (wintypes.HWND, ctypes.POINTER(wintypes.DWORD))
    user32.RegisterWindowMessageW.argtypes = (wintypes.LPCWSTR,)
    user32.RegisterWindowMessageW.restype = wintypes.UINT
    return user32


def quit_message():
    return _user32().RegisterWindowMessageW('TabExWorkTimeAgent.Quit')


def find_agent(base=None):
    return _user32().FindWindowW(None, agent_title(base)) or 0


def window_pid(window):
    import ctypes
    from ctypes import wintypes
    pid = wintypes.DWORD()
    _user32().GetWindowThreadProcessId(window, ctypes.byref(pid))
    return pid.value


def _kernel32():
    import ctypes
    from ctypes import wintypes
    kernel32 = ctypes.WinDLL('kernel32', use_last_error=True)
    kernel32.OpenProcess.argtypes = (wintypes.DWORD, wintypes.BOOL, wintypes.DWORD)
    kernel32.OpenProcess.restype = wintypes.HANDLE
    kernel32.WaitForSingleObject.argtypes = (wintypes.HANDLE, wintypes.DWORD)
    kernel32.CloseHandle.argtypes = (wintypes.HANDLE,)
    kernel32.QueryFullProcessImageNameW.argtypes = (
        wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR, ctypes.POINTER(wintypes.DWORD))
    return kernel32


def agent_executable(base=None):
    """正在运行的后台进程的程序路径；未运行返回空字符串。"""
    window = find_agent(base)
    return process_path(window_pid(window)) if window else ''


def process_path(pid):
    """进程的程序路径；进程不存在或无权读取时返回空字符串。"""
    import ctypes
    from ctypes import wintypes
    kernel32 = _kernel32()
    handle = kernel32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
    if not handle:
        return ''
    try:
        buffer = ctypes.create_unicode_buffer(32768)
        size = wintypes.DWORD(len(buffer))
        return buffer.value if kernel32.QueryFullProcessImageNameW(handle, 0, buffer, ctypes.byref(size)) else ''
    finally:
        kernel32.CloseHandle(handle)


def stop_agent(base=None, timeout=8.0):
    """请求后台进程退出并等待；返回之前是否在运行。"""
    window = find_agent(base)
    if not window:
        return False
    pid = window_pid(window)
    if pid in (0, os.getpid()):
        return False
    kernel32 = _kernel32()
    handle = kernel32.OpenProcess(0x00100000, False, pid)  # SYNCHRONIZE
    _user32().PostMessageW(window, quit_message(), 0, 0)
    if handle:
        try:
            kernel32.WaitForSingleObject(handle, int(timeout * 1000))
        finally:
            kernel32.CloseHandle(handle)
    return True


def agent_command():
    if getattr(sys, 'frozen', False):
        return [sys.executable, AGENT_ARGUMENT]
    interpreter = os.path.join(os.path.dirname(sys.executable), 'pythonw.exe')
    if not os.path.isfile(interpreter):
        interpreter = sys.executable
    return [interpreter, '-OO', os.path.join(get_app_base_dir(), 'TabEx.py'), AGENT_ARGUMENT]


def launch_agent(command=None):
    if command is None:
        if find_agent():
            return False
        command = agent_command()
    environment = dict(os.environ, PYINSTALLER_RESET_ENVIRONMENT='1')
    flags = getattr(subprocess, 'DETACHED_PROCESS', 0) | getattr(subprocess, 'CREATE_NEW_PROCESS_GROUP', 0)
    subprocess.Popen(command, cwd=os.path.dirname(command[0]), close_fds=True, creationflags=flags, env=environment,
                     stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return True


def startup_shortcut_path():
    from .system import get_startup_shortcut_paths
    return os.path.join(os.path.dirname(get_startup_shortcut_paths()[0]), STARTUP_SHORTCUT)


def write_autostart():
    from .system import write_startup_shortcut
    command = agent_command()
    write_startup_shortcut(command[0], startup_shortcut_path(), subprocess.list2cmdline(command[1:]))


def set_enabled(store, enabled):
    """开启或关闭自动记录，同时维护开机启动项和后台进程。历史记录始终保留。"""
    if enabled:
        write_autostart()
        data = store.update(lambda current: current.raw.update(enabled=True))
        launch_agent()
        return data
    path = startup_shortcut_path()
    if os.path.exists(path):
        os.remove(path)
    data = store.update(lambda current: current.raw.update(enabled=False))
    stop_agent()
    return data


def agent_build():
    """当前程序文件的标识。更新或重新打包后与正在运行的后台进程不同，据此换成新版本。"""
    from .constants import APP_VERSION
    if getattr(sys, 'frozen', False):
        files = [sys.executable]
    else:
        folder = os.path.dirname(os.path.abspath(__file__))
        files = [os.path.join(folder, name) for name in os.listdir(folder) if name.startswith('worktime')]
    return f'{APP_VERSION}/{max(int(os.path.getmtime(path)) for path in files if os.path.isfile(path))}'


def ensure_running(store=None):
    """已启用时补齐丢失或失效的启动项，并确保运行的是当前版本的后台进程。"""
    from .system import read_shortcut_target
    path = startup_shortcut_path()
    outdated = find_agent() and (store or WorkTimeStore()).load().raw.get('agent') != agent_build()
    if outdated or not os.path.isfile(path) or not os.path.exists(read_shortcut_target(path)):
        write_autostart()
    if outdated:
        stop_agent()
    return launch_agent()
