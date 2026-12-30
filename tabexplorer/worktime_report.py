"""工时记录的文字描述，以及自动保存到本地的 HTML / TXT 文件；不依赖 Qt。"""

from dataclasses import dataclass
from datetime import date, timedelta
import html
import json
import os
import unicodedata

from . import i18n, worktime

from .debuglog import debug_print
from .i18n import tr
from .json_store import atomic_write_bytes


HTML_FILE, TXT_FILE = '工时记录.html', '工时记录.txt'
_WEEKDAYS = ('周一', '周二', '周三', '周四', '周五', '周六', '周日')

_HTML_STYLE = """
:root { color-scheme: light dark; --bg: #fff; --fg: #24292f; --muted: #6b7280; --line: #e5e7eb; --card: #f7f8fa;
  --done: #15803d; --short: #dc2626; --core: #b45309; --active: #2563eb; --holiday: #be185d; }
@media (prefers-color-scheme: dark) { :root { --bg: #1f1f1f; --fg: #e5e7eb; --muted: #9ca3af; --line: #3a3a3a;
  --card: #292929; --done: #4ade80; --short: #f87171; --core: #fbbf24; --active: #60a5fa; --holiday: #f472b6; } }
body { max-width: 860px; margin: 32px auto; padding: 0 16px; background: var(--bg); color: var(--fg);
  font: 14px/1.6 "Segoe UI", "Microsoft YaHei UI", sans-serif; }
h1 { font-size: 22px; margin: 0; }
h2 { font-size: 16px; margin: 28px 0 0; }
p { margin: 4px 0 10px; color: var(--muted); }
table { width: 100%; border-collapse: collapse; font-variant-numeric: tabular-nums; }
th { background: var(--card); color: var(--muted); font-weight: 600; }
th, td { padding: 7px 10px; border-bottom: 1px solid var(--line); text-align: left; }
.done { color: var(--done); } .short { color: var(--short); } .active { color: var(--active); }
.core, .incomplete, .absent { color: var(--core); } .weekend, .off { color: var(--muted); }
.holiday { color: var(--holiday); }
"""


@dataclass(frozen=True)
class DayRow:
    """表格中的一天；cells 与 headers()[1:] 对应。"""

    day: date
    record: worktime.DayRecord
    status: str
    cells: tuple
    taken: int = 0  # 没有记录时登记的请假分钟数



def duration_text(minutes):
    if minutes < 60:
        return tr('{} 分钟').format(minutes)
    if minutes % 60 == 0:
        return tr('{} 小时').format(minutes // 60)
    return tr('{} 小时 {} 分').format(minutes // 60, minutes % 60)


def weekday_text(day):
    return tr(_WEEKDAYS[day.weekday()])


def clock_text(moment, day):
    """HH:MM；过零点的时刻注明次日。"""
    text = moment.strftime('%H:%M')
    return tr('次日 {}').format(text) if moment.date() > day else text


def remaining_minutes(record, now):
    return max(0, int((record.leave_at - now.replace(second=0, microsecond=0)).total_seconds() // 60))


def status_labels():
    return {
        worktime.ACTIVE: tr('进行中'), worktime.DONE: tr('达标'), worktime.SHORT: tr('工时不足'),
        worktime.CORE: tr('核心时间不足'), worktime.WEEKEND: tr('周末'), worktime.INCOMPLETE: tr('缺少离开时间'),
        worktime.OFF: tr('休假'), worktime.HOLIDAY: tr('节假日'), worktime.ABSENT: tr('无记录'),
    }


def leave_type_labels():
    return {'annual': tr('年假'), 'sick': tr('病假'), 'compensatory': tr('调休'), 'personal': tr('事假'),
            'other': tr('其他')}


def taken_text(data, day, minutes):
    """“已请年假 2 小时”；未指定类型时为“已请假 2 小时”。"""
    kind = data.leave_type(day)
    if kind == 'other':
        return tr('已请假 {}').format(duration_text(minutes))
    return tr('已请{} {}').format(leave_type_labels()[kind], duration_text(minutes))


def leave_breakdown_text(totals):
    """“年假 4 小时、病假 2 小时”。"""
    labels = leave_type_labels()
    return tr('、').join(f'{labels[kind]} {duration_text(minutes)}' for kind, minutes in totals.items())


def day_type_text(data, day):
    """当天类型的说明，例如“节假日 · 元旦”“调休上班”。"""
    if data.full_day(day):
        return tr('全天请假')
    kind, holiday = data.day_type(day), data.holidays.get(day)
    if kind == worktime.HOLIDAY:
        return f"{tr('节假日')} · {tr(holiday.name)}"
    if kind == worktime.WORK:
        return tr('调休上班') if day.weekday() >= 5 else tr('工作日')
    return status_labels()[kind]


def core_text(record, now):
    gaps = record.core_gaps(now)
    if not gaps:
        return ''
    periods = '、'.join(f'{a:%H:%M}–{b:%H:%M}' for a, b in gaps)
    return tr('核心缺勤 {}').format(periods)


def attendance_text(record, now, rules):
    worked = record.minutes_at(now, rules)
    hours = tr('工时已满') if worked + record.taken_minutes >= record.required_minutes else tr('工时未满')
    core = core_text(record, now)
    if not core:
        core = (tr('核心时段未结束') if record.ongoing(now) and now < worktime.at(record.day, rules['core_end'])
                else tr('核心时间达标'))
    status = record.status(now)
    result = {worktime.DONE: tr('考勤正常'), worktime.ACTIVE: tr('进行中')}.get(status, tr('考勤待确认'))
    return ' · '.join((hours, core, result))


def leave_text(issue):
    """需请假时长；与实际缺勤不同时一并说明。"""
    text = tr('需请假 {}').format(duration_text(issue.leave_minutes))
    if issue.record is not None and issue.record.missing_minutes != issue.leave_minutes:
        text += tr('（实际缺 {}）').format(duration_text(issue.record.missing_minutes))
    return text


STATUS_COLUMN = 5  # headers() 中“状态”的位置


def headers():
    return [tr('日期'), tr('上班'), tr('可下班'), tr('离开'), tr('工时'), tr('状态'), tr('需请假'), tr('备注')]


def _cells(data, day, record, status, now):
    ongoing = False
    if record is None:
        times = ('—',) * 4
        missing = data.rules_for(day)['work_minutes'] - data.leave(day)
        leave = duration_text(missing) if status == worktime.ABSENT else ''
    else:
        ongoing = record.ongoing(now) or record.last <= record.first
        times = (clock_text(record.first, day), clock_text(record.leave_at, day) if record.workday else '—',
                 '—' if ongoing else clock_text(record.last, day),
                 '—' if ongoing else duration_text(record.worked_minutes))
        leave = (duration_text(record.leave_minutes) if not ongoing and record.leave_minutes
                 and status in (worktime.SHORT, worktime.CORE) else '')
    entry = data.raw['days'].get(day.isoformat())
    note = entry.get('note') if isinstance(entry, dict) and isinstance(entry.get('note'), str) else ''
    kind, holiday = data.day_type(day), data.holidays.get(day)
    special = (tr(holiday.name) if kind == worktime.HOLIDAY
               else tr('调休上班') if kind == worktime.WORK and day.weekday() >= 5 else '')
    taken = data.leave(day) if kind == worktime.WORK else 0
    label = tr('全天请假') if data.full_day(day) else status_labels()[status]
    slight = record is not None and not ongoing and status in (worktime.SHORT, worktime.CORE) and not record.leave_minutes
    return (*times, label, leave, ' · '.join(filter(None, (
        special,
        core_text(record, now) if record else '',
        tr('仅提醒：差 {}').format(duration_text(record.missing_minutes)) if slight else '',
        taken_text(data, day, taken) if taken else '',
        tr('已手动修改') if record is not None and record.manual else '',
        tr('已处理') if data.handled(day) and (leave or slight) else '', note))))


def month_rows(data, year, month, now):
    """该月需要显示的每一天，新的在前：有记录、休假、节假日，或开始记录后全天没有记录的工作日。"""
    first = date(year, month, 1)
    day = min((first + timedelta(days=32)).replace(day=1) - timedelta(days=1), worktime.work_date(now))
    rows = []
    while day >= first:
        status = data.day_status(day, now)
        if status:
            record = data.record(day)
            taken = data.leave(day) if record is None and data.day_type(day) == worktime.WORK else 0
            rows.append(DayRow(day, record, status, _cells(data, day, record, status, now), taken))
        day -= timedelta(days=1)
    return rows


_SECTIONS = {}  # (格式, 年, 月) -> (内容标识, 内容)；只缓存本月之前的月份


def _month_fingerprint(data, year, month, shared, entries):
    days = monthrange_days(year, month)
    holidays = [(day.isoformat(), item.name, item.off) for day in days
                for item in (data.holidays.get(day),) if item is not None]
    return json.dumps([shared, sorted(entries, key=lambda item: item[0]), holidays], sort_keys=True, default=str)


def monthrange_days(year, month):
    day = date(year, month, 1)
    while day.month == month:
        yield day
        day += timedelta(days=1)


def month_sections(data, now, render):
    """[render(data, 年, 月, 行, now)]，新的在前，跳过没有内容的月份。

    本月之前的月份内容没变时沿用上次的结果，记录积累多年后也只重新生成本月。"""
    today = worktime.work_date(now)
    earliest = data.earliest_day()
    grouped = {}
    for key, entry in data.raw['days'].items():
        grouped.setdefault(key[:7], []).append((key, entry))
    shared = [data.raw['rules'], data.raw['rule_history'], str(data.since()), i18n._app_language]
    result = []
    year, month = today.year, today.month
    while earliest is not None and (year, month) >= (earliest.year, earliest.month):
        name = (render.__name__, year, month)
        fingerprint = None
        if (year, month) < (today.year, today.month):
            fingerprint = _month_fingerprint(data, year, month, shared, grouped.get(f'{year:04d}-{month:02d}', []))
        cached = _SECTIONS.get(name)
        if fingerprint is not None and cached is not None and cached[0] == fingerprint:
            content = cached[1]
        else:
            rows = month_rows(data, year, month, now)
            content = render(data, year, month, rows, now) if rows else None
            if fingerprint is not None:
                _SECTIONS[name] = fingerprint, content
        if content is not None:
            result.append(content)
        year, month = (year, month - 1) if month > 1 else (year - 1, 12)
    return result


def summary_text(rows, now, data=None):
    summary = worktime.summarize([row.record for row in rows if row.record is not None], now)
    parts = [tr('记录 {} 天').format(summary['days'])]
    if summary['average_minutes'] is not None:
        parts.append(tr('平均 {}').format(duration_text(summary['average_minutes'])))
    for text, count in ((tr('工时不足 {} 天'), summary['short']), (tr('核心时间不足 {} 天'), summary['core']),
                        (tr('无记录 {} 天'), sum(row.status == worktime.ABSENT for row in rows))):
        if count:
            parts.append(text.format(count))
    taken = leave_total(rows)
    full = sum(row.status == worktime.OFF and row.taken > 0 for row in rows)
    if full:
        parts.append(tr('全天请假 {} 天').format(full))
    if taken:
        text = tr('已请假 {}').format(duration_text(taken))
        totals = data.leave_by_type(row.day for row in rows) if data is not None else {}
        if len(totals) > 1 or (totals and 'other' not in totals):
            text += tr('（{}）').format(leave_breakdown_text(totals))
        parts.append(text)
    for text, minutes in ((tr('工作日加班 {}'), summary['workday_extra_minutes']),
                          (tr('休息日加班 {}'), summary['rest_extra_minutes'])):
        if minutes:
            parts.append(text.format(duration_text(minutes)))
    return ' · '.join(parts)


def leave_total(rows):
    """这些天已请假的分钟数，包括没有记录但登记了请假的工作日。"""
    total = 0
    for row in rows:
        if row.record is not None:
            total += row.record.taken_minutes if row.record.workday else 0
        else:
            total += row.taken
    return total


def issue_reasons(issue, rules):
    """说明某天为什么需要处理：迟到、早退或缺少记录。"""
    record = issue.record
    if record is None:
        return [tr('全天没有记录')]
    if record.taken_minutes and issue.leave_minutes:
        prefix = [tr('已请假 {}').format(duration_text(record.taken_minutes))]
    else:
        prefix = []
    if issue.leave_minutes is None:
        return [tr('缺少离开时间，请核对')]
    reasons = []
    for a, b in record.gaps:
        reasons.append(tr('核心缺勤 {}').format(f'{a:%H:%M}–{b:%H:%M}') + ' · ' +
                       duration_text(int((b - a).total_seconds() // 60)))
    if record.worked_minutes + record.taken_minutes < record.required_minutes:
        text = tr('工时不足') + ' · ' + tr('可下班 {}').format(clock_text(record.leave_at, record.day))
        if reasons:
            reasons[-1] += ' · ' + text
        else:
            reasons.append(text)
    if not issue.leave_minutes:
        reasons.append(tr('仅提醒：差 {}').format(duration_text(record.missing_minutes)))
    return reasons + prefix


def rule_text(rules):
    return tr('满 {} 小时，另加午休 {} 分钟；核心时间 {}–{}。').format(
        f"{rules['work_minutes'] / 60:g}", rules['lunch_minutes'], rules['core_start'], rules['core_end'])


@dataclass(frozen=True)
class ClockTip:
    title: str
    caption: str = ''
    rows: tuple[tuple[str, str], ...] = ()
    progress: int | None = None
    warning: bool = False


def _clock_title(record, now, worked):
    if record.core_gaps(now):
        return tr('核心时间不足')
    if record.fixed_end:
        return tr('今日已结束') if not record.workday or record.status(now) == worktime.DONE else status_labels()[record.status(now)]
    extra = worked - record.required_minutes if record.workday else worked
    if not record.workday or (record.status(now) == worktime.DONE and extra > 0):
        return tr('加班 {}').format(duration_text(extra))
    minutes = remaining_minutes(record, now)
    if not minutes:
        return tr('已达标')
    if minutes <= 60:
        return tr('还剩 {}').format(duration_text(minutes))
    return None


def clock_tooltip(data, now):
    """标题栏时钟使用短标题和两列明细，托盘菜单仍使用单行摘要。"""
    day = worktime.work_date(now)
    record = data.record(day)
    if record is None:
        return ClockTip(today_summary(data, now))

    rules = data.rules_for(day)
    worked = record.minutes_at(now, rules)
    title = _clock_title(record, now, worked)
    caption = ''
    if title is None:
        title = clock_text(record.leave_at, day)
        caption = tr('预计下班')
    rows = [(tr('到岗'), clock_text(record.first, day))]
    if record.fixed_end:
        rows.append((tr('离开'), clock_text(record.last, day)))
    elif record.workday and (record.core_gaps(now) or 0 < remaining_minutes(record, now) <= 60):
        rows.append((tr('可下班时间'), clock_text(record.leave_at, day)))
    rows.append((tr('已工作'), duration_text(worked)))
    progress = None
    if record.workday:
        progress = min(1000, 1000 * worked // max(1, record.required_minutes - record.taken_minutes))
        gaps = record.core_gaps(now)
        if gaps:
            rows.extend((tr('核心缺勤') if i == 0 else '', f'{a:%H:%M}–{b:%H:%M}')
                        for i, (a, b) in enumerate(gaps))
        elif record.status(now) != worktime.INCOMPLETE:
            core = tr('达标')
            if record.ongoing(now) and now < worktime.at(day, rules['core_end']):
                core = tr('未开始') if now < worktime.at(day, rules['core_start']) else tr('进行中')
            rows.append((tr('核心时段'), core))

    return ClockTip(title, caption, tuple(rows), progress,
                    record.status(now) in (worktime.CORE, worktime.SHORT, worktime.INCOMPLETE))


def today_summary(data, now):
    """一行文字概括今天，用于托盘提示和菜单。"""
    day = worktime.work_date(now)
    if data.enabled and data.day_status(day, now) == worktime.OFF:
        return day_type_text(data, day)
    record = data.record(day) if data.enabled else None
    if record is None:
        return tr('今天还没有记录')
    if not record.workday:
        if record.fixed_end:
            return tr('今日已结束') + ' ' + clock_text(record.last, day)
        return tr('今天是{}，{} 开始使用电脑').format(
            day_type_text(data, record.day), clock_text(record.first, record.day))
    text = tr('{} 上班 · {} 可下班').format(
        clock_text(record.first, record.day), clock_text(record.leave_at, record.day))
    if record.fixed_end:
        text = tr('今日已结束') + ' ' + clock_text(record.last, day)
    return text + ' · ' + attendance_text(record, now, data.rules_for(day))


# ==================== 自动保存 ====================

def report_folder(store, data):
    return data.export['folder'] or default_folder(store)


def default_folder(store):
    return os.path.join(os.path.dirname(os.path.abspath(store.path)), '工时记录')


BACKUP_FOLDER = '备份'
BACKUP_KEEP = 24  # 保留最近 24 个月的备份


def backup_folder(store, data):
    return os.path.join(report_folder(store, data), BACKUP_FOLDER)


def backup_data(store, data, now):
    """每月把 worktime.json 备份到报表目录的“备份”文件夹，文件名带年月；当月已有备份时不重复写。

    备份内容取自已读取并校验过的数据，记录文件损坏时不会把坏文件当成备份。只保留最近 BACKUP_KEEP 份。
    返回新写入的备份路径，当月已有备份或没有记录时返回空字符串。"""
    if not data.raw['days']:
        return ''
    today = worktime.work_date(now)
    folder = backup_folder(store, data)
    path = os.path.join(folder, f'worktime-{today:%Y-%m}.json')
    if os.path.exists(path):
        return ''
    os.makedirs(folder, exist_ok=True)
    atomic_write_bytes(path, json.dumps(data.raw, ensure_ascii=False, indent=2).encode('utf-8'))
    old = sorted(name for name in os.listdir(folder)
                 if name.startswith('worktime-') and name.endswith('.json') and len(name) == len('worktime-0000-00.json'))
    for name in old[:-BACKUP_KEEP]:
        try:
            os.remove(os.path.join(folder, name))
        except OSError:
            pass
    return path



def html_table(rows):
    escape = html.escape
    lines = ['<table><thead><tr>', *(f'<th>{escape(text)}</th>' for text in headers()), '</tr></thead><tbody>']
    for row in rows:
        lines.append(f'<tr><td>{row.day:%m-%d} {escape(weekday_text(row.day))}</td>')
        for index, text in enumerate(row.cells, 1):
            style = f' class="{row.status}"' if index == STATUS_COLUMN else ''
            lines.append(f'<td{style}>{escape(text)}</td>')
        lines.append('</tr>')
    lines.append('</tbody></table>')
    return ''.join(lines)


def html_page(title, body, style=''):
    return ('<!DOCTYPE html>\n<html><head><meta charset="utf-8">\n'
            '<meta name="viewport" content="width=device-width, initial-scale=1">\n'
            f'<title>{html.escape(title)}</title><style>{_HTML_STYLE}{style}</style></head><body>\n'
            f'<h1>{html.escape(title)}</h1>\n' + '\n'.join(body) + '\n</body></html>\n')


def _html_month(data, year, month, rows, now):
    return f'<h2>{year}-{month:02d}</h2><p>{html.escape(summary_text(rows, now, data))}</p>\n' + html_table(rows)


def render_html(data, now):
    body = [f'<p>{html.escape(rule_text(data.rules))}</p>', *month_sections(data, now, _html_month)]
    return html_page(tr('工时记录'), body)


def _pad(text, width):
    """中文按两个字符宽度对齐。"""
    return text + ' ' * max(0, width - _width(text))


def _width(text):
    return sum(2 if unicodedata.east_asian_width(char) in 'WF' else 1 for char in text)


def _txt_month(data, year, month, rows, now):
    table = [headers()] + [[f'{row.day:%m-%d} {weekday_text(row.day)}', *row.cells] for row in rows]
    widths = [max(_width(line[index]) for line in table) for index in range(len(table[0]))]
    lines = ['', f'[{year}-{month:02d}] {summary_text(rows, now, data)}']
    lines += ['  '.join(_pad(text, width) for text, width in zip(line, widths)).rstrip() for line in table]
    return lines


def render_txt(data, now):
    lines = [tr('工时记录'), rule_text(data.rules)]
    for section in month_sections(data, now, _txt_month):
        lines += section
    return '\r\n'.join(lines) + '\r\n'


def csv_rows(rows, now):
    """CSV 用完整日期和十进制小时，便于在表格软件中计算。"""
    today = worktime.work_date(now)
    for row in reversed(rows):
        record = row.record
        ended = record is not None and row.day != today and record.last > record.first
        cells = ['' if text == '—' else text for text in row.cells]
        cells[2] = record.last.strftime('%Y-%m-%d %H:%M') if ended else ''
        cells[3] = f'{record.worked_minutes / 60:.2f}' if ended else ''
        yield [row.day.isoformat(), *cells]


def save_reports(store, now):
    """按设置把全部记录保存为 HTML / TXT；内容没变时不写盘。返回启用的文件路径，失败时抛出 OSError。
    不论是否开启 HTML / TXT，都会按月备份记录文件。


    生成报表用单独的锁：记录文件只在读取时短暂加锁，生成报表时不会阻塞其他进程写入记录。"""
    def write(data):
        try:
            backup_data(store, data, now)
        except OSError as error:  # 备份失败不影响报表，下次保存时再试
            debug_print(f'[WorkTime] backup failed: {error}')

        targets = [(name, render, encoding) for key, name, render, encoding in (
            ('html', HTML_FILE, render_html, 'utf-8'), ('txt', TXT_FILE, render_txt, 'utf-8-sig')) if data.export[key]]
        if not targets:
            return []
        folder = report_folder(store, data)
        os.makedirs(folder, exist_ok=True)
        paths = []
        for name, render, encoding in targets:
            path = os.path.join(folder, name)
            write_if_changed(path, render(data, now).encode(encoding))
            paths.append(path)
        return paths

    with store.report_lock():
        return write(store.load())


def write_if_changed(path, content):
    try:
        with open(path, 'rb') as source:
            if source.read() == content:
                return
    except FileNotFoundError:
        pass
    atomic_write_bytes(path, content)
