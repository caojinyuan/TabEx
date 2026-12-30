"""工时月报：单个 HTML 文件，包含汇总、每日工时图、上下班时间图和明细表，离线可看、可打印。"""

from calendar import monthrange
from datetime import date, datetime, time as clock_time
import html
import math
import os

from . import worktime
from .i18n import tr
from .worktime_report import (
    duration_text, html_page, html_table, issue_reasons, leave_text, leave_total, leave_type_labels, month_rows,
    report_folder, rule_text, status_labels, weekday_text, write_if_changed,
)

_WIDTH, _LEFT, _RIGHT = 860, 44, 8
_STYLE = """
.cards { display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px; margin: 16px 0; }
@media (max-width: 640px) { .cards { grid-template-columns: repeat(2, 1fr); } }
.card { background: var(--card); border: 1px solid var(--line); border-radius: 8px; padding: 10px 14px; }
.card b { display: block; font-size: 19px; color: var(--fg); } .card span { color: var(--muted); font-size: 12px; }
svg { width: 100%; height: auto; display: block; }
svg text { fill: var(--muted); font-size: 11px; } svg .value { fill: var(--fg); font-size: 10px; }
svg .grid { stroke: var(--line); } svg .target { stroke: var(--active); stroke-dasharray: 5 4; }
svg .free { fill: var(--card); } svg .free.holiday { fill: var(--holiday); opacity: .12; } svg .band { fill: var(--active); opacity: .1; }
svg .bar.done { fill: var(--done); } svg .bar.short { fill: var(--short); } svg .bar.core { fill: var(--core); }
svg .bar.active { fill: var(--active); } svg .bar.incomplete { fill: var(--core); }
svg .bar.weekend, svg .bar.off { fill: var(--muted); } svg .bar.holiday, svg text.holiday { fill: var(--holiday); }
.legend { display: flex; flex-wrap: wrap; gap: 4px 16px; color: var(--muted); font-size: 12px; margin: 6px 0; }
.legend i { display: inline-block; width: 10px; height: 10px; border-radius: 2px; margin-right: 5px; }
ul { margin: 6px 0; padding-left: 20px; }
@media print { body { margin: 0; } .card, th, svg * { print-color-adjust: exact; -webkit-print-color-adjust: exact; } }
"""


def _hours(moment, day):
    """相对当天零点的小时数，过零点的时刻大于 24。"""
    return (moment - datetime.combine(day, clock_time(), worktime.BEIJING)).total_seconds() / 3600


class _Chart:
    """每天一列的 SVG；value() 把数值换算为纵坐标。"""

    def __init__(self, year, month, height, low, high, downward=False):
        self.days = monthrange(year, month)[1]
        self.year, self.month = year, month
        self.top, self.bottom, self.height = 16, height - 22, height
        self.low, self.high, self.downward = low, high, downward
        self.step = (_WIDTH - _LEFT - _RIGHT) / self.days
        self.parts = []

    def x(self, day):
        return _LEFT + (day - 1) * self.step

    def y(self, value):
        ratio = (min(self.high, max(self.low, value)) - self.low) / (self.high - self.low)
        return self.top + (self.bottom - self.top) * (ratio if self.downward else 1 - ratio)

    def background(self, data):
        for number in range(1, self.days + 1):
            day, kind = number, data.day_type(date(self.year, self.month, number))
            if kind == worktime.WORK:
                continue
            self.parts.append(f'<rect class="free {kind}" x="{self.x(day):.1f}" y="{self.top}" width="{self.step:.1f}" '
                              f'height="{self.bottom - self.top}"/>')

    def axis(self, values, label):
        for value in values:
            y = self.y(value)
            self.parts.append(f'<line class="grid" x1="{_LEFT}" x2="{_WIDTH - _RIGHT}" y1="{y:.1f}" y2="{y:.1f}"/>'
                              f'<text x="{_LEFT - 6}" y="{y + 4:.1f}" text-anchor="end">{label(value)}</text>')
        for day in range(1, self.days + 1):
            self.text(day, self.height - 6, str(day))

    def text(self, day, y, content, style=''):
        name = f' class="{style}"' if style else ''
        self.parts.append(f'<text{name} x="{self.x(day) + self.step / 2:.1f}" y="{y:.1f}" '
                          f'text-anchor="middle">{html.escape(content)}</text>')

    def bar(self, day, start, end, status, title):
        top, bottom = sorted((self.y(start), self.y(end)))
        self.parts.append(
            f'<rect class="bar {status}" x="{self.x(day) + self.step * .18:.1f}" y="{top:.1f}" rx="2" '
            f'width="{self.step * .64:.1f}" height="{max(1.5, bottom - top):.1f}"><title>{html.escape(title)}</title></rect>')

    def render(self, label):
        return (f'<svg viewBox="0 0 {_WIDTH} {self.height}" role="img" aria-label="{html.escape(label)}">'
                + ''.join(self.parts) + '</svg>')


def _title(row):
    return f'{row.day:%m-%d} {weekday_text(row.day)}  ' + ' / '.join(text for text in row.cells if text and text != '—')


def _month_rules(data, year, month, now):
    """该月最后一天（本月为今天）适用的规则。"""
    return data.rules_for(min(date(year, month, monthrange(year, month)[1]), worktime.work_date(now)))


def _hours_chart(data, year, month, rows, now):
    target = _month_rules(data, year, month, now)['work_minutes'] / 60
    finished = [row for row in rows if row.record is not None and row.cells[3] != '—']
    high = max(10, math.ceil(max([target + 1] + [row.record.worked_minutes / 60 for row in finished])))
    chart = _Chart(year, month, 230, 0, high)
    chart.background(data)
    chart.axis(range(0, high + 1, 2), lambda value: f'{value}h')
    for row in finished:
        hours = row.record.worked_minutes / 60
        chart.bar(row.day.day, 0, hours, row.status, _title(row))
        chart.text(row.day.day, chart.y(hours) - 4, f'{hours:.1f}', 'value')
    marks = {worktime.OFF: tr('假'), worktime.HOLIDAY: tr('休'), worktime.ABSENT: tr('无')}
    for row in rows:
        if row.record is None:
            chart.text(row.day.day, chart.bottom - 6, marks[row.status], row.status)
    y = chart.y(target)
    chart.parts.append(f'<line class="target" x1="{_LEFT}" x2="{_WIDTH - _RIGHT}" y1="{y:.1f}" y2="{y:.1f}"/>')
    return chart.render(tr('每日工时'))


def _times_chart(data, year, month, rows, now):
    shown = []
    for row in rows:
        if row.record is not None:
            end = now if row.record.ongoing(now) else row.record.last
            shown.append((row, _hours(row.record.first, row.day), _hours(max(end, row.record.first), row.day)))
    low = min([8] + [math.floor(start) for _row, start, _end in shown])
    high = max([20] + [math.ceil(end) for _row, _start, end in shown])
    chart = _Chart(year, month, 260, low, high, downward=True)
    chart.background(data)
    day, rules = date(year, month, 1), _month_rules(data, year, month, now)
    top, bottom = (chart.y(_hours(worktime.at(day, rules[key]), day)) for key in ('core_start', 'core_end'))
    chart.parts.append(f'<rect class="band" x="{_LEFT}" y="{top:.1f}" width="{_WIDTH - _LEFT - _RIGHT}" '
                       f'height="{bottom - top:.1f}"/>')
    chart.axis(range(low + low % 2, high + 1, 2), lambda value: f'{value % 24:02d}:00')
    for row, start, end in shown:
        chart.bar(row.day.day, start, end, row.status, _title(row))
    return chart.render(tr('上下班时间'))


def _legend(statuses):
    colors = {worktime.DONE: 'done', worktime.SHORT: 'short', worktime.CORE: 'core', worktime.INCOMPLETE: 'core',
              worktime.ACTIVE: 'active', worktime.WEEKEND: 'muted', worktime.OFF: 'muted',
              worktime.HOLIDAY: 'holiday'}
    labels = status_labels()
    return '<div class="legend">' + ''.join(
        f'<span><i style="background: var(--{color})"></i>{html.escape(labels[status])}</span>'
        for status, color in colors.items() if status in statuses) + '</div>'


def render_month(data, year, month, now):
    rows = month_rows(data, year, month, now)
    records = [row.record for row in rows if row.record is not None]
    summary = worktime.summarize(records, now)
    last = date(year, month, monthrange(year, month)[1])
    issues = [issue for issue in data.issues(date(year, month, 1), now, include_handled=True) if issue.day <= last]
    leave = sum(issue.leave_minutes or 0 for issue in issues if issue.record is not None)
    taken = leave_total(rows)
    leave_types = data.leave_by_type(row.day for row in rows)
    absent = sum(row.status == worktime.ABSENT for row in rows)
    full = sum(row.status == worktime.OFF and row.taken > 0 for row in rows)
    off = sum(row.status == worktime.OFF for row in rows) - full
    average = summary['average_minutes']
    cards = [
        (tr('出勤'), tr('{} 天').format(summary['days'])),
        (tr('总工时'), tr('{} 小时').format(f"{summary['total_minutes'] / 60:.1f}")),
        (tr('平均每天'), duration_text(average) if average is not None else '—'),
        (tr('达标'), tr('{} 天').format(summary['done'])),
        (tr('不足或迟到早退'), tr('{} 天').format(summary['short'] + summary['core'])),
        *([(tr('还需请假'), duration_text(leave))] if leave else []),
        (tr('全天请假'), tr('{} 天').format(full)),
        (tr('已请假'), duration_text(taken)),
        *((label, duration_text(leave_types.get(kind, 0))) for kind, label in leave_type_labels().items()
          if kind in leave_types),
        (tr('休假 / 无记录'), tr('{} / {} 天').format(off, absent)),
        (tr('工作日加班'), tr('{} 小时').format(f"{summary['workday_extra_minutes'] / 60:.1f}")),
        (tr('休息日加班'), tr('{} 小时').format(f"{summary['rest_extra_minutes'] / 60:.1f}")),
    ]
    escape = html.escape
    body = [f'<p>{escape(rule_text(_month_rules(data, year, month, now)))}</p>', '<div class="cards">' + ''.join(
        f'<div class="card"><span>{escape(name)}</span><b>{escape(value)}</b></div>' for name, value in cards) + '</div>']
    if rows:
        body += [f"<h2>{escape(tr('每日工时'))}</h2>", _hours_chart(data, year, month, rows, now),
                 _legend({row.status for row in rows}),
                 f"<h2>{escape(tr('上下班时间'))}</h2><p>{escape(tr('浅色横条为核心时间。'))}</p>",
                 _times_chart(data, year, month, rows, now)]
    if issues:
        body.append(f"<h2>{escape(tr('考勤检查'))}</h2><ul>")
        for issue in issues:
            text = f'{issue.day:%m-%d} {weekday_text(issue.day)}  ' + '；'.join(
                issue_reasons(issue, data.rules_for(issue.day)))
            if issue.leave_minutes and issue.record is not None:
                text += ' · ' + leave_text(issue)
            if issue.handled:
                text += ' · ' + tr('已处理')
            body.append(f'<li>{escape(text)}</li>')
        body.append('</ul>')
    body.append(f"<h2>{escape(tr('明细'))}</h2>")
    body.append(html_table(rows) if rows else f"<p>{escape(tr('这个月没有记录'))}</p>")
    return html_page(f"{tr('工时月报')} {year}-{month:02d}", body, _STYLE)


def save_month(store, year, month, now):
    """生成月报文件并返回路径；每次打开前重新生成，保证是最新数据。"""
    def write(data):
        folder = report_folder(store, data)
        os.makedirs(folder, exist_ok=True)
        path = os.path.join(folder, f'工时月报-{year}-{month:02d}.html')
        write_if_changed(path, render_month(data, year, month, now).encode('utf-8'))
        return path

    with store.report_lock():
        return write(store.load())
