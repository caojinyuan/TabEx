"""工时记录：下班时间计算、重启与跨天归属、手动修正、后台进程的锁屏 / 解锁处理和窗口操作。"""

import csv
from datetime import date, datetime, timedelta, timezone
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import time
import unittest
from unittest.mock import Mock, patch

from PyQt5.QtWidgets import QApplication

from tabexplorer import i18n, worktime, worktime_holidays, worktime_month, worktime_report
from tabexplorer.worktime import ACTIVE, BEIJING, CORE, DONE, INCOMPLETE, SHORT, WEEKEND

ROOT = Path(__file__).resolve().parents[1]
MONDAY = date(2026, 12, 28)


def moment(text, day=MONDAY):
    return datetime.fromisoformat(f'{day.isoformat()}T{text}').replace(tzinfo=BEIJING)


NEXT_WEEK = moment('12:00', MONDAY + timedelta(days=7))


class StoreCase(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.store = worktime.WorkTimeStore(str(self.root / 'worktime.json'))

    def record(self, first, last=None, day=MONDAY):
        data = worktime.WorkTimeData()
        data.observe(moment(first, day))
        if last:
            data.observe(moment(last, day))
        return data.record(day)


class WorkTimeRuleTests(StoreCase):
    def test_leave_time_needs_full_hours_lunch_and_core_end(self):
        for first, leave in (('08:30:00', '17:00'), ('08:30:59', '17:00'), ('09:30:00', '18:00'),
                             ('07:00:00', '16:00'), ('10:15:00', '18:45')):
            with self.subTest(first=first):
                self.assertEqual(self.record(first).leave_at.strftime('%H:%M'), leave)

    def test_status_after_the_day_ends(self):
        for first, last, expected in (
                ('08:30', '17:00', DONE), ('08:30', '16:59', SHORT), ('09:31', '18:30', CORE),
                ('07:00', '15:45', CORE), ('08:30', None, INCOMPLETE)):
            with self.subTest(first=first, last=last):
                self.assertEqual(self.record(first, last).status(NEXT_WEEK), expected)
        self.assertEqual(self.record('10:00', '11:00', MONDAY - timedelta(days=1)).status(NEXT_WEEK), WEEKEND)

    def test_today_is_judged_by_the_clock_not_by_the_last_lock(self):
        record = self.record('08:30', '12:00')
        self.assertEqual(record.status(moment('16:59:59')), ACTIVE)
        self.assertEqual(record.status(moment('17:00')), DONE)

    def test_times_are_beijing_regardless_of_source_timezone_and_cross_midnight(self):
        data = worktime.WorkTimeData()
        data.observe(datetime(2026, 12, 28, 0, 30, tzinfo=timezone.utc))
        data.observe(moment('00:40', MONDAY + timedelta(days=1)))
        self.assertEqual(list(data.raw['days']), ['2026-12-28'])
        record = data.record(MONDAY)
        self.assertEqual(record.first.strftime('%H:%M'), '08:30')
        self.assertEqual(record.worked_minutes, 15 * 60 + 40)

    def test_new_day_starts_at_three(self):
        tuesday = MONDAY + timedelta(days=1)
        self.assertEqual(worktime.work_date(moment('02:59:59', tuesday)), MONDAY)
        self.assertEqual(worktime.work_date(moment('03:00', tuesday)), tuesday)

    def test_invalid_rules_fall_back_to_defaults(self):
        self.assertEqual(worktime.normalize_rules({'work_minutes': -1, 'lunch_minutes': 'x', 'core_start': '16:00',
                                                   'core_end': '09:00'}), worktime.DEFAULT_RULES)

    def test_month_summary_ignores_weekend_and_today(self):
        data = worktime.WorkTimeData()
        for day, first, last in ((21, '08:30', '17:00'), (22, '08:30', '15:00'), (26, '10:00', '11:00'),
                                 (28, '08:30', '09:00')):
            data.observe(moment(first, date(2026, 12, day)))
            data.observe(moment(last, date(2026, 12, day)))
        summary = worktime.summarize(data.month(2026, 12), moment('09:00'))
        self.assertEqual(summary, {'days': 4, 'average_minutes': 420, 'short': 1, 'core': 0, 'done': 1,
                                   'total_minutes': 900, 'extra_minutes': 60, 'workday_extra_minutes': 0,
                                   'rest_extra_minutes': 60})

    def test_leave_needed_counts_only_lunch_actually_taken(self):
        for first, last, worked, leave in (
                ('08:30', '12:00', 210, 270), ('08:30', '12:10', 210, 270), ('13:00', '18:00', 300, 180),
                ('10:15', '18:45', 480, 45), ('10:15', '18:00', 435, 45), ('07:00', '15:45', 495, 15),
                ('08:30', '17:00', 480, 0), ('08:30', '08:40', 10, 470)):
            with self.subTest(first=first, last=last):
                record = self.record(first, last)
                self.assertEqual((record.worked_minutes, record.missing_minutes), (worked, leave))
                self.assertEqual(record.leave_minutes, {270: 300, 180: 180, 45: 60, 15: 60, 0: 0, 470: 480}[leave])
        self.assertEqual(self.record('13:00').leave_at, moment('21:00'))
        self.assertEqual(self.record('12:10').leave_at, moment('20:30'))

    def test_issue_reasons_tell_late_from_early(self):
        data = worktime.WorkTimeData()
        for day, first, last in ((21, '10:15', '18:45'), (22, '08:30', '15:00'), (23, '10:00', '15:00')):
            data.observe(moment(first, date(2026, 12, day)))
            data.observe(moment(last, date(2026, 12, day)))
        issues = data.issues(date(2026, 12, 1), moment('09:00', date(2026, 12, 24)))
        reasons = [worktime_report.issue_reasons(issue, data.rules) for issue in issues]
        self.assertEqual([len(item) for item in reasons], [1, 1, 2])
        self.assertIn('45', reasons[0][0])
        self.assertIn('17:00', reasons[1][0])

    def test_vacation_days_are_grouped_across_weekend_and_can_be_marked_off(self):
        data = worktime.WorkTimeData()
        for day in (date(2026, 12, 23), MONDAY + timedelta(days=2)):
            data.observe(moment('08:30', day))
            data.observe(moment('17:30', day))
        now = moment('08:35', MONDAY + timedelta(days=2))
        issues = data.pending_issues(now)
        self.assertEqual([issue.day.day for issue in issues], [24, 25, 28, 29])
        self.assertTrue(all(issue.leave_minutes == 480 for issue in issues))
        self.assertEqual([len(group) for group in data.group_issues(issues)], [4])
        self.assertEqual(set(data.raw['days']), {'2026-12-23', '2026-12-30'})
        data.mark([issue.day for issue in issues], kind=worktime.OFF)
        self.assertEqual(data.pending_issues(now), [])
        self.assertEqual(data.day_status(MONDAY, now), worktime.OFF)

    def test_days_before_recording_began_are_not_absences(self):
        data = worktime.WorkTimeData()
        data.observe(moment('08:30'))
        data.edit(date(2026, 12, 1), moment('08:30', date(2026, 12, 1)), moment('17:30', date(2026, 12, 1)))
        self.assertEqual(data.pending_issues(moment('08:30', MONDAY + timedelta(days=1)))[0].day, MONDAY)

    def test_swapped_weekend_counts_as_workday(self):
        data = worktime.WorkTimeData()
        saturday = date(2026, 12, 26)
        data.observe(moment('08:30', saturday))
        data.observe(moment('15:00', saturday))
        self.assertEqual(data.pending_issues(moment('09:00')), [])
        data.mark([saturday], kind=worktime.WORK)
        self.assertEqual(data.pending_issues(moment('09:00'))[0].leave_minutes, 120)

    def test_holidays_and_swapped_workdays_are_recognized(self):
        data = worktime.WorkTimeData()
        for text, kind in (('2026-10-01', worktime.HOLIDAY), ('2026-10-03', worktime.HOLIDAY),
                           ('2026-10-10', worktime.WORK), ('2026-10-11', WEEKEND), ('2026-10-12', worktime.WORK),
                           ('2027-01-01', worktime.HOLIDAY), ('2027-01-31', worktime.WORK),
                           ('2027-02-14', worktime.WORK), ('2035-10-01', worktime.WORK)):
            with self.subTest(day=text):
                self.assertEqual(data.day_type(date.fromisoformat(text)), kind)
        data.mark([date(2026, 10, 1)], kind=worktime.WORK)
        self.assertEqual(data.day_type(date(2026, 10, 1)), worktime.WORK)

    def test_holidays_are_not_absences_but_missed_swapped_workday_is(self):
        data = worktime.WorkTimeData()
        for day in (date(2026, 9, 30), date(2026, 10, 2), date(2026, 10, 8), date(2026, 10, 9)):
            data.observe(moment('08:30', day))
            data.observe(moment('17:30', day))
        now = moment('08:35', date(2026, 10, 12))
        self.assertEqual([issue.day for issue in data.pending_issues(now)], [date(2026, 10, 10)])
        rows = {row.day.day: row for row in worktime_report.month_rows(data, 2026, 10, now)}
        self.assertEqual((rows[1].status, rows[1].cells[-1]), (worktime.HOLIDAY, '国庆节'))
        self.assertEqual((rows[2].status, rows[2].cells[1]), (worktime.HOLIDAY, '—'))
        self.assertNotIn(11, rows)

    def test_leave_text_states_rounded_and_actual_time(self):
        data = worktime.WorkTimeData()
        data.observe(moment('08:30'))
        data.observe(moment('15:41'))
        text = worktime_report.leave_text(data.pending_issues(moment('09:00', MONDAY + timedelta(days=1)))[0])
        self.assertIn('2 小时', text)
        self.assertIn('1 小时 19 分', text)

    def test_attendance_url_accepts_only_web_addresses(self):
        for text, expected in (('hr.example.com/a', 'http://hr.example.com/a'), ('https://hr', 'https://hr'),
                               ('file:///c:/x.exe', ''), ('javascript:alert(1)', ''), ('http://', ''), (None, '')):
            with self.subTest(text=text):
                self.assertEqual(worktime.normalize_url(text), expected)


class WorkTimeImprovementTests(StoreCase):
    def test_core_gaps_today_and_after_midnight_exclude_lunch_and_leave(self):
        data = worktime.WorkTimeData()
        data.observe(moment('10:00'))
        data.observe(moment('18:30'))
        record = data.record(MONDAY)
        for now in (moment('10:05'), moment('18:30'), NEXT_WEEK):
            self.assertEqual(record.status(now), CORE)
            self.assertEqual(record.core_gaps(now), ((moment('09:30'), moment('10:00')),))
        data.edit(MONDAY, last=moment('11:30'), leave=60)
        record = data.record(MONDAY)
        self.assertEqual(record.status(moment('18:30')), SHORT)
        self.assertEqual(record.core_gaps(moment('18:30')), ((moment('12:30'), moment('16:00')),))
        self.assertEqual(record.status(moment('18:30')), record.status(NEXT_WEEK))
        data.edit(MONDAY, last=moment('15:00'))
        self.assertIn('09:30–10:00、15:00–16:00', worktime_report.month_rows(data, 2026, 12, moment('18:30'))[0].cells[-1])

    def test_minor_shortfalls_only_warn_but_five_minutes_round_up(self):
        for first, last, missing, leave in [('08:30', '16:59', 1, 0), ('09:34', '18:04', 4, 0),
                                             ('08:30', '16:55', 5, 60), ('09:35', '18:05', 5, 60)]:
            with self.subTest(first=first, last=last):
                data = worktime.WorkTimeData()
                data.observe(moment(first))
                data.observe(moment(last))
                issue = data.pending_issues(NEXT_WEEK)[0]
                self.assertEqual((issue.record.missing_minutes, issue.leave_minutes), (missing, leave))
                row = next(row for row in worktime_report.month_rows(data, 2026, 12, NEXT_WEEK) if row.day == MONDAY)
                self.assertEqual(row.cells[5], '1 小时' if leave else '')
                if not leave:
                    self.assertIn('仅提醒', row.cells[-1])
                    self.assertNotIn('还需请假', worktime_month.render_month(data, 2026, 12, NEXT_WEEK))

    def test_full_day_suppresses_automatic_hours_without_losing_them(self):
        data = worktime.WorkTimeData()
        data.observe(moment('08:30'))
        data.observe(moment('17:00'))
        data.set_leave(MONDAY, 480, 'annual')
        data.observe(moment('22:05'))
        self.assertEqual(data.month(2026, 12), [])
        row = worktime_report.month_rows(data, 2026, 12, moment('22:06'))[0]
        self.assertEqual(row.cells[:5], ('—', '—', '—', '—', '全天请假'))
        self.assertEqual(data.leave_by_type([MONDAY]), {'annual': 480})
        data.set_leave(MONDAY, 0, '')
        self.assertEqual(data.record(MONDAY).last, moment('22:05'))

    def test_rule_change_applies_only_from_effective_date(self):
        data = worktime.WorkTimeData()
        for day in (date(2026, 12, 21), MONDAY):
            data.observe(moment('08:30', day))
            data.observe(moment('17:00', day))
        data.set_rules(dict(data.rules, work_minutes=540), MONDAY)
        self.assertEqual(data.record(date(2026, 12, 21)).status(NEXT_WEEK), DONE)
        self.assertEqual(data.record(MONDAY).status(NEXT_WEEK), SHORT)
        self.assertEqual(data.rules['work_minutes'], 540)
        data.set_rules(dict(data.rules, work_minutes=600), MONDAY)
        self.assertEqual(len(data.raw['rule_history']), 2)
        self.assertEqual(data.rules_for(MONDAY)['work_minutes'], 600)
        reloaded = worktime.WorkTimeData(json.loads(json.dumps(data.raw)))
        self.assertEqual(reloaded.record(date(2026, 12, 21)).status(NEXT_WEEK), DONE)

    def test_unchanged_rules_do_not_create_history(self):
        data = worktime.WorkTimeData()
        data.set_rules(dict(data.rules, notify=False), MONDAY)
        self.assertEqual(data.raw['rule_history'], [])
        self.assertFalse(data.rules['notify'])

    def test_hourly_leave_offsets_hours_and_core_time(self):
        data = worktime.WorkTimeData()
        data.observe(moment('08:30'))
        data.observe(moment('15:00'))
        self.assertEqual(data.record(MONDAY).leave_minutes, 120)
        data.mark([MONDAY], leave=120)
        record = data.record(MONDAY)
        self.assertEqual((record.status(NEXT_WEEK), record.leave_minutes, record.taken_minutes), (DONE, 0, 120))
        self.assertEqual(record.leave_at, moment('15:00'))
        rows = worktime_report.month_rows(data, 2026, 12, NEXT_WEEK)
        self.assertIn('已请假 2 小时', next(row for row in rows if row.day == MONDAY).cells[-1])
        self.assertIn('已请假 2 小时', worktime_report.summary_text(rows, NEXT_WEEK))
        data.mark([MONDAY], leave=60)
        self.assertEqual(data.record(MONDAY).status(NEXT_WEEK), SHORT)
        self.assertEqual(data.record(MONDAY).leave_minutes, 60)

    def test_leave_types_are_saved_and_counted_separately(self):
        data = worktime.WorkTimeData()
        tuesday, wednesday = MONDAY + timedelta(days=1), MONDAY + timedelta(days=2)
        for day in (MONDAY, tuesday, wednesday):
            data.observe(moment('08:30', day))
            data.observe(moment('15:00', day))
        data.edit(MONDAY, leave=120, leave_type='annual')
        data.edit(tuesday, leave=120, leave_type='sick')
        data.edit(wednesday, leave=60, leave_type='annual')
        data.edit(date(2026, 12, 24), leave=480, leave_type='compensatory')
        self.assertEqual(data.leave_by_type(MONDAY + timedelta(days=offset) for offset in range(-4, 3)),
                         {'annual': 180, 'sick': 120, 'compensatory': 480})
        data.edit(MONDAY, leave=0, leave_type='annual')
        self.assertNotIn('leave_type', data.raw['days'][MONDAY.isoformat()])
        now = moment('09:00', date(2027, 1, 4))
        rows = worktime_report.month_rows(data, 2026, 12, now)
        self.assertIn('已请病假 2 小时', next(row for row in rows if row.day == tuesday).cells[-1])
        text = worktime_report.summary_text(rows, now, data)
        self.assertIn('年假 1 小时、病假 2 小时、调休 8 小时', text)
        page = worktime_month.render_month(data, 2026, 12, now)
        for label in ('病假', '调休', '工作日加班', '休息日加班'):
            self.assertIn(label, page)
        self.assertNotIn('事假', page)

    def test_overtime_is_split_into_workday_and_rest_day(self):
        data = worktime.WorkTimeData()
        saturday = MONDAY - timedelta(days=2)
        data.observe(moment('08:30'))
        data.observe(moment('19:00'))
        data.observe(moment('10:00', saturday))
        data.observe(moment('13:00', saturday))
        summary = worktime.summarize(data.month(2026, 12), NEXT_WEEK)
        self.assertEqual((summary['workday_extra_minutes'], summary['rest_extra_minutes']), (120, 150))
        self.assertEqual(summary['extra_minutes'], 270)
        text = worktime_report.summary_text(worktime_report.month_rows(data, 2026, 12, NEXT_WEEK), NEXT_WEEK)
        self.assertIn('工作日加班 2 小时', text)
        self.assertIn('休息日加班 2 小时 30 分', text)

    def test_morning_leave_moves_core_start(self):
        data = worktime.WorkTimeData()
        data.observe(moment('11:30'))
        data.observe(moment('20:00'))
        data.mark([MONDAY], leave=120)
        record = data.record(MONDAY)
        self.assertEqual(record.status(NEXT_WEEK), DONE)
        self.assertEqual(record.leave_at, moment('18:00'))

    def test_full_day_leave_without_record_is_not_absent(self):
        data = worktime.WorkTimeData()
        data.observe(moment('08:30', date(2026, 12, 23)))
        data.observe(moment('17:30', date(2026, 12, 23)))
        data.mark([date(2026, 12, 24)], leave=480)
        data.mark([date(2026, 12, 25)], leave=240)
        issues = data.pending_issues(moment('09:00'))
        self.assertEqual([(issue.day.day, issue.leave_minutes) for issue in issues], [(25, 240)])
        self.assertEqual(data.day_status(date(2026, 12, 24), moment('09:00')), worktime.OFF)

    def test_early_morning_overtime_belongs_to_previous_day(self):
        data = worktime.WorkTimeData()
        tuesday = MONDAY + timedelta(days=1)
        for text in ('02:50', '03:10', '03:35'):
            data.observe(moment(text, tuesday))
        data.observe(moment('08:30'))
        self.assertEqual(data.automatic(MONDAY), (moment('08:30'), moment('03:35', tuesday)))
        self.assertEqual(data.automatic(tuesday), (None, None))
        data.observe(moment('04:30', tuesday))
        self.assertEqual(data.automatic(tuesday)[0], moment('04:30', tuesday))

    def test_overtime_continuity_ignores_input_order(self):
        store = worktime.WorkTimeStore(str(self.root / 'w.json'))
        tuesday = MONDAY + timedelta(days=1)
        store.observe([moment('03:20', tuesday), moment('08:30'), moment('02:55', tuesday)])
        self.assertEqual(store.load().automatic(tuesday), (None, None))

    def test_attendance_check_covers_days_since_last_check(self):
        data = worktime.WorkTimeData()
        data.observe(moment('08:30', date(2026, 9, 1)))
        data.observe(moment('17:30', date(2026, 9, 1)))
        data.observe(moment('08:30', date(2026, 9, 2)))
        data.observe(moment('12:00', date(2026, 9, 2)))
        now = moment('09:00')
        self.assertNotIn(date(2026, 9, 2), [issue.day for issue in data.pending_issues(now)])
        data.raw['checked'] = '2026-09-02'
        self.assertIn(date(2026, 9, 2), [issue.day for issue in data.pending_issues(now)])


class WorkTimeStoreTests(StoreCase):
    def test_manual_edit_overrides_and_restores_without_losing_automatic_times(self):
        self.store.observe([moment('09:10'), moment('17:40')])
        self.store.update(lambda data: data.edit(MONDAY, moment('08:30'), None, '客户现场'))
        self.store.observe([moment('09:05'), moment('18:00')])
        record = self.store.load().record(MONDAY)
        self.assertEqual((record.first, record.last, record.note, record.manual),
                         (moment('08:30'), moment('18:00'), '客户现场', True))
        self.store.update(lambda data: data.edit(MONDAY))
        self.assertEqual(self.store.load().record(MONDAY).first, moment('09:05'))

    def test_unreadable_file_is_never_overwritten_with_empty_data(self):
        self.store.observe([moment('08:30')])
        content = Path(self.store.path).read_bytes()
        with patch('tabexplorer.json_store.open', side_effect=PermissionError('busy')), \
                patch.object(worktime.time, 'sleep'), self.assertRaises(OSError):
            self.store.observe([moment('17:00')])
        self.assertEqual(Path(self.store.path).read_bytes(), content)

    def test_concurrent_processes_do_not_lose_updates(self):
        script = ("import sys; from datetime import timedelta; from tabexplorer import worktime as w\n"
                  "s = w.WorkTimeStore(sys.argv[1]); base = w.at(w.date(2026, 1, 1), '08:00')\n"
                  "for i in range(12): s.observe([base + timedelta(days=int(sys.argv[2]) + i)])")
        workers = [subprocess.Popen([sys.executable, '-c', script, self.store.path, str(offset)], cwd=ROOT)
                   for offset in (0, 12, 24)]
        self.assertEqual([worker.wait(60) for worker in workers], [0, 0, 0])
        self.assertEqual(len(self.store.load().raw['days']), 36)

    def test_csv_opens_in_excel_and_neutralizes_formulas(self):
        self.store.observe([moment('08:30'), moment('17:30')])
        data = self.store.update(lambda current: current.edit(MONDAY, note='=1+1'))
        target = self.root / 'out.csv'
        worktime.export_csv(str(target), worktime_report.csv_rows(
            worktime_report.month_rows(data, 2026, 12, NEXT_WEEK - timedelta(days=6)), NEXT_WEEK), list('abcdefgh'))
        self.assertTrue(target.read_bytes().startswith(b'\xef\xbb\xbf'))
        with target.open(encoding='utf-8-sig', newline='') as source:
            row = list(csv.reader(source))[1]
        self.assertEqual(row[:5], ['2026-12-28', '08:30', '17:00', '2026-12-28 17:30', '8.50'])
        self.assertEqual(row[-1], "'=1+1")


class WorkTimeReportTests(StoreCase):
    def test_reports_cover_all_months_in_custom_folder_and_escape_notes(self):
        folder = self.root / '自定义' / '目录'
        self.store.observe([moment('08:30'), moment('17:30'), moment('09:00', date(2026, 11, 30))])
        self.store.update(lambda data: (data.edit(MONDAY, note='<script>'),
                                        data.raw.update(export={'folder': str(folder)}))[0])
        paths = worktime_report.save_reports(self.store, NEXT_WEEK)
        self.assertEqual([Path(path).name for path in paths], ['工时记录.html', '工时记录.txt'])
        page = Path(paths[0]).read_text(encoding='utf-8')
        self.assertIn('&lt;script&gt;', page)
        self.assertNotIn('<script>', page)
        text = Path(paths[1]).read_text(encoding='utf-8-sig')
        self.assertLess(text.index('[2026-12]'), text.index('[2026-11]'))
        with patch('tabexplorer.worktime_report.atomic_write_bytes') as write:
            worktime_report.save_reports(self.store, NEXT_WEEK)
        write.assert_not_called()

    def test_monthly_backup_is_written_once_per_month_and_old_ones_pruned(self):
        self.store.observe([moment('08:30'), moment('17:30')])
        self.store.update(lambda data: data.raw['export'].update(html=False, txt=False))
        folder = self.root / '工时记录' / worktime_report.BACKUP_FOLDER
        folder.mkdir(parents=True)
        for month in range(1, 26):
            (folder / f'worktime-{2020 + month // 13}-{(month - 1) % 12 + 1:02d}.json').write_text('{}')
        worktime_report.save_reports(self.store, NEXT_WEEK)
        backup = folder / 'worktime-2027-01.json'  # NEXT_WEEK 为 2027-01-04
        self.assertEqual(json.loads(backup.read_text(encoding='utf-8'))['days'], self.store.load().raw['days'])
        self.assertEqual(len(list(folder.glob('worktime-*.json'))), worktime_report.BACKUP_KEEP)
        self.store.observe([moment('18:00')])
        worktime_report.save_reports(self.store, NEXT_WEEK)
        self.assertNotIn('18:00', backup.read_text(encoding='utf-8'))
        worktime_report.save_reports(self.store, moment('09:00', date(2027, 2, 1)))
        self.assertTrue((folder / 'worktime-2027-02.json').exists())

    def test_backup_failure_does_not_block_reports(self):
        self.store.observe([moment('08:30')])
        with patch('tabexplorer.worktime_report.backup_data', side_effect=OSError('disk full')):
            paths = worktime_report.save_reports(self.store, NEXT_WEEK)
        self.assertTrue(paths)

    def test_past_months_are_reused_until_their_content_changes(self):
        self.store.observe([moment('08:30'), moment('17:30'), moment('09:00', date(2026, 11, 30))])
        now = NEXT_WEEK
        worktime_report.save_reports(self.store, now)
        calls = []
        original = worktime_report.month_rows
        with patch('tabexplorer.worktime_report.month_rows', side_effect=lambda *args: calls.append(args[1:3])
                   or original(*args)):
            worktime_report.save_reports(self.store, now)
            self.assertNotIn((2026, 11), calls)
            self.store.update(lambda data: data.edit(date(2026, 11, 30), note='外出'))
            worktime_report.save_reports(self.store, now)
        self.assertIn((2026, 11), calls)
        self.assertIn('外出', (self.root / '工时记录' / '工时记录.txt').read_text(encoding='utf-8-sig'))

    def test_report_generation_does_not_hold_the_record_lock(self):
        self.store.observe([moment('08:30')])
        seen = []
        original = worktime_report.render_txt

        def render(data, now):
            self.store.observe([moment('08:00')])  # 记录锁若仍被占用，这里会超时
            seen.append(True)
            return original(data, now)

        with patch('tabexplorer.worktime_report.render_txt', side_effect=render):
            worktime_report.save_reports(self.store, NEXT_WEEK)
        self.assertEqual(seen, [True])

    def test_month_report_has_charts_table_and_check_results(self):
        import xml.etree.ElementTree as ElementTree
        from tabexplorer.worktime_month import save_month
        self.store.observe([moment('08:30'), moment('15:00'), moment('08:30', date(2026, 12, 23)),
                            moment('23:59', date(2026, 12, 23)), moment('02:00', date(2026, 12, 24))])
        self.store.update(lambda data: data.edit(MONDAY, note='<b>'))
        now = moment('09:00', MONDAY + timedelta(days=1))
        page = Path(save_month(self.store, 2026, 12, now)).read_text(encoding='utf-8')
        charts = [ElementTree.fromstring('<svg' + part.split('</svg>')[0] + '</svg>')
                  for part in page.split('<svg')[1:]]
        bars = [[item for item in chart.iter('rect') if item.get('class', '').startswith('bar')] for chart in charts]
        self.assertEqual([len(items) for items in bars], [2, 2])
        self.assertEqual({item.get('class') for item in bars[0]}, {'bar done', 'bar short'})
        self.assertIn('&lt;b&gt;', page)
        self.assertNotIn('<b>&lt;', page)
        self.assertEqual(page.count('<li>'), 3)
        empty = Path(save_month(self.store, 2026, 10, now)).read_text(encoding='utf-8')
        self.assertNotIn('<svg', empty)

    def test_formats_can_be_disabled_and_relative_folder_is_rejected(self):
        data = self.store.update(lambda current: current.raw.update(
            export=worktime.normalize_export({'html': False, 'txt': False, 'folder': 'relative'})))
        self.assertEqual(data.export['folder'], '')
        self.assertEqual(worktime_report.save_reports(self.store, NEXT_WEEK), [])
        self.assertFalse((self.root / '工时记录').exists())


class HolidayUpdateTests(StoreCase):
    @staticmethod
    def items(year):
        return [(f'{year}-10-0{number}', '国庆节', True) for number in range(1, 8)]

    def test_download_adds_new_year_and_is_reloaded(self):
        self.store.observe([moment('08:30')])
        signature, now = self.store.signature(), moment('09:00', date(2027, 11, 20))
        self.assertTrue(worktime_holidays.update_due(self.store.holiday_path, now))
        asked = []
        self.assertTrue(worktime_holidays.update(
            self.store.holiday_path, now, lambda year: asked.append(year) or self.items(year)))
        self.assertEqual(asked, [2027, 2028])
        self.assertNotEqual(self.store.signature(), signature)
        self.assertEqual(self.store.load().day_type(date(2028, 10, 2)), worktime.HOLIDAY)
        self.assertFalse(worktime_holidays.update_due(self.store.holiday_path, now + timedelta(days=6)))
        self.assertTrue(worktime_holidays.update_due(self.store.holiday_path, now + timedelta(days=7)))

    def test_failed_unpublished_or_invalid_data_keeps_existing_schedule(self):
        path, now = self.store.holiday_path, moment('09:00', date(2027, 11, 20))
        worktime_holidays.update(path, now, self.items)
        content = Path(path).read_bytes()
        self.assertFalse(worktime_holidays.update(path, now, Mock(side_effect=OSError('offline'))))
        self.assertEqual(Path(path).read_bytes(), content)
        for bad in (None, [], [('2028-01-01', '元旦', True)], self.items(2028) + [('2028-10-10', '国庆节', False)],
                    self.items(2030)):
            with self.subTest(bad=bad):
                self.assertTrue(worktime_holidays.update(path, now, lambda _year, bad=bad: bad))
                self.assertIn(2028, worktime_holidays.load(path).years)
        Path(path).write_text('{broken', encoding='utf-8')
        self.assertEqual(self.store.load().day_type(date(2027, 1, 1)), worktime.HOLIDAY)

    def test_official_schedule_wins_over_downloaded_data(self):
        wrong = [('2027-01-01', '元旦', True), ('2027-01-04', '元旦', True)] + self.items(2027)
        calendar = worktime_holidays.HolidayCalendar({2027: worktime_holidays.parse_year(2027, wrong)})
        self.assertIsNone(calendar.get(date(2027, 1, 4)))

        self.assertEqual(calendar.get(date(2027, 10, 2)).name, '国庆节')
        self.assertFalse(calendar.get(date(2027, 1, 31)).off)

    def test_checks_daily_until_next_year_is_published(self):
        path, now = self.store.holiday_path, moment('09:00', date(2027, 10, 20))
        worktime_holidays.update(path, now, lambda _year: None)
        self.assertTrue(worktime_holidays.update_due(path, now + timedelta(days=1)))
        worktime_holidays.update(path, now, self.items)
        self.assertFalse(worktime_holidays.update_due(path, now + timedelta(days=1)))
        self.assertTrue(worktime_holidays.update_due(path, now + timedelta(days=7)))
        summer = moment('09:00', date(2028, 6, 1))
        worktime_holidays.update(path, summer, lambda _year: None)
        self.assertFalse(worktime_holidays.update_due(path, summer + timedelta(days=1)))


class QtCase(StoreCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        super().setUp()
        self.addCleanup(i18n._set_app_language, i18n._app_language)
        i18n._set_app_language('zh')


class WorkTimeAgentTests(QtCase):
    def test_late_arrival_never_gets_a_success_popup(self):
        agent = self.agent(moment('10:00'))
        self.now = moment('18:30')
        with patch.object(agent, '_show_reminder') as show:
            agent.tick()
            show.assert_not_called()
        self.assertIn('09:30–10:00', agent.tray.setToolTip.call_args.args[0])

    def setUp(self):
        super().setUp()
        self.update_holidays = Mock()

    def test_holiday_update_is_requested_when_due_and_not_repeated(self):
        agent = self.agent(moment('08:30'))
        for text in ('08:31', '08:32', '14:32'):
            self.now = self.input = moment(text)
            agent.tick()
            time.sleep(0.05)
        self.assertEqual(self.update_holidays.call_count, 2)
        worktime_holidays.update(self.store.holiday_path, self.now, lambda _year: None)
        self.now = self.input = moment('22:00')
        agent.tick()
        time.sleep(0.05)
        self.assertEqual(self.update_holidays.call_count, 2)

    def agent(self, now, last_input=None, locked=False, logon=None):
        from tabexplorer.worktime_agent import WorkTimeAgent
        self.store.update(lambda data: data.raw.update(enabled=True))
        self.now, self.input, self.is_locked = now, last_input or now, locked
        with patch('tabexplorer.worktime_agent.QSystemTrayIcon.show'):
            agent = WorkTimeAgent(self.store, clock=lambda: self.now, last_input=lambda: self.input,
                                  locked=lambda: self.is_locked, logon=lambda _now: logon, busy=lambda: False,
                                  update_holidays=self.update_holidays)
        agent.tray = Mock()
        self.addCleanup(agent.deleteLater)
        self.addCleanup(agent.timer.stop)
        return agent

    def times(self, day=MONDAY):
        return self.store.load().automatic(day)

    def test_restart_keeps_first_time_and_extends_last(self):
        self.agent(moment('08:31'), logon=moment('08:30'))
        self.assertEqual(self.times(), (moment('08:30'), moment('08:31')))
        logon = Mock(return_value=moment('14:00'))
        self.agent(moment('14:01'), logon=None)._start_recording(logon)
        logon.assert_not_called()
        self.assertEqual(self.times(), (moment('08:30'), moment('14:01')))

    def test_overnight_lock_then_unlock_starts_a_new_day(self):
        agent = self.agent(moment('08:30'))
        self.now, self.input = moment('17:20'), moment('17:05')
        agent.on_lock()
        self.assertEqual(self.times(), (moment('08:30'), moment('17:05')))
        tuesday = MONDAY + timedelta(days=1)
        self.is_locked, self.now, self.input = True, moment('07:00', tuesday), moment('06:59', tuesday)
        agent.tick()
        self.assertEqual(self.times(tuesday), (None, None))
        self.now = moment('08:40', tuesday)
        agent.on_unlock()
        self.assertEqual(self.times(tuesday)[0], moment('08:40', tuesday))
        self.assertEqual(self.times()[1], moment('17:05'))

    def test_unlocked_overnight_without_input_does_not_create_a_record(self):
        agent = self.agent(moment('17:00'))
        tuesday = MONDAY + timedelta(days=1)
        self.now = moment('07:00', tuesday)
        agent.tick()
        self.assertEqual(self.times(tuesday), (None, None))
        self.now = self.input = moment('08:35', tuesday)
        agent.tick()
        self.assertEqual(self.times(tuesday)[0], moment('08:35', tuesday))

    def test_missed_unlock_event_is_recovered_by_polling(self):
        agent = self.agent(moment('06:10'), locked=True, logon=moment('06:00'))
        self.assertEqual(self.times(), (None, None))
        self.is_locked, self.now = False, moment('08:30')
        agent.tick()
        self.assertEqual(self.times()[0], moment('08:30'))

    def test_suspend_saves_pending_times(self):
        agent = self.agent(moment('08:30'))
        self.now = self.input = moment('10:00')
        agent.tick()
        self.input = moment('10:01')
        agent.on_suspend()
        self.assertEqual(self.times()[1], moment('10:01'))

    def test_failed_save_is_retried(self):
        agent = self.agent(moment('08:30'))
        self.input = moment('17:10')
        with patch.object(self.store, 'observe', side_effect=OSError('disk full')):
            agent.on_lock()
        self.is_locked = True
        agent.tick()
        self.assertEqual(self.times()[1], moment('17:10'))

    def test_pops_up_once_when_hours_are_met_even_after_agent_restart(self):
        agent = self.agent(moment('08:30'))
        with patch('tabexplorer.worktime_dialog.LeaveReminder.present') as present:
            for text in ('16:59', '17:00', '17:01'):
                self.now = self.input = moment(text)
                agent.tick()
            present.assert_called_once()
            self.agent(moment('17:05')).tick()
            present.assert_called_once()

    def test_popup_waits_for_lock_and_full_screen_to_end(self):
        agent = self.agent(moment('08:30'))
        agent._busy = lambda: self.busy
        with patch('tabexplorer.worktime_dialog.LeaveReminder.present') as present:
            self.is_locked, self.busy, self.now = True, False, moment('17:00')
            agent.tick()
            self.is_locked, self.busy, self.now = False, True, moment('17:20')
            agent.tick()
            present.assert_not_called()
            self.busy, self.now = False, moment('18:30')
            agent.tick()
            present.assert_called_once()

    def test_attendance_popup_after_vacation_once_a_day_until_handled(self):
        """连休三天后回来：不会补造记录，到岗后弹一次；关闭后当天不再弹，下个工作日继续，处理后停止。"""
        from tabexplorer.worktime_attendance import AttendanceDialog
        self.store.observe([moment('08:30', date(2026, 12, 23)), moment('17:30', date(2026, 12, 23))])
        with patch.object(AttendanceDialog, 'present') as present:
            agent = self.agent(moment('08:30'), locked=True)
            agent.tick()
            present.assert_not_called()
            self.is_locked = False
            agent.tick()
            present.assert_called_once()
            self.assertEqual([[issue.day.day for issue in group] for group in agent._attendance.groups], [[24, 25]])
            agent.tick()
            present.assert_called_once()
            agent._attendance.reject()
            self.agent(moment('10:00')).tick()
            present.assert_called_once()
            tuesday = MONDAY + timedelta(days=1)
            later = self.agent(moment('08:30', tuesday))
            later.tick()
            self.assertEqual(present.call_count, 2)
            later._attendance.all_button.click()
            later._attendance.reject()
            wednesday = MONDAY + timedelta(days=2)
            self.store.observe([moment('17:30'), moment('17:30', tuesday)])
            self.agent(moment('08:30', wednesday)).tick()
            self.assertEqual(present.call_count, 2)
        self.assertNotIn('first', self.store.load().raw['days']['2026-12-24'])

    def test_attendance_popup_skips_weekend(self):
        from tabexplorer.worktime_attendance import AttendanceDialog
        self.store.observe([moment('08:30', date(2026, 12, 25)), moment('12:00', date(2026, 12, 25))])
        with patch.object(AttendanceDialog, 'present') as present:
            self.agent(moment('10:00', date(2026, 12, 26))).tick()
            present.assert_not_called()
            self.agent(moment('08:30')).tick()
            present.assert_called_once()

    def test_reports_follow_records_and_failure_does_not_lose_data(self):
        agent = self.agent(moment('08:30'))
        report = self.root / '工时记录' / '工时记录.txt'
        self.assertIn('08:30', report.read_text(encoding='utf-8-sig'))
        with patch('tabexplorer.worktime_report.atomic_write_bytes', side_effect=OSError('drive removed')):
            for text in ('08:20', '08:10'):
                agent._remember(moment(text))
                self.assertTrue(agent.flush())
        agent.tray.showMessage.assert_called_once()
        self.assertEqual(self.times()[0], moment('08:10'))

    def test_disabling_elsewhere_stops_the_agent(self):
        agent = self.agent(moment('08:30'))
        self.store.update(lambda data: data.raw.update(enabled=False))
        with patch.object(agent, 'quit') as quit_agent:
            agent.tick()
        quit_agent.assert_called_once()
        self.assertFalse(agent.timer.isActive())


class WorkTimeFeatureSwitchTests(QtCase):
    def test_clock_tooltip_keeps_each_cell_on_one_line(self):
        from PyQt5.QtWidgets import QLabel, QProgressBar
        from tabexplorer.titlebar import _StatusCard
        data = worktime.WorkTimeData({'enabled': True})
        data.observe(moment('07:22'))
        card = _StatusCard(None, worktime_report.clock_tooltip(data, moment('14:00')))
        self.addCleanup(card.deleteLater)
        card.grab()
        self.assertEqual(card.findChild(QProgressBar).value(), 368 * 1000 // 480)
        labels = card.findChildren(QLabel)
        self.assertEqual([label.text() for label in labels],
                         ['16:00', '预计下班', '到岗', '07:22', '已工作', '6 小时 8 分', '核心时段', '进行中'])
        for label in labels:
            self.assertGreaterEqual(label.width(), label.sizeHint().width(), label.text())
            self.assertGreaterEqual(label.height(), label.sizeHint().height(), label.text())
        self.assertGreater(labels[0].font().pointSizeF(), labels[2].font().pointSizeF())

    def test_clock_tooltip_survives_quick_reentry(self):
        from PyQt5.QtCore import QEvent
        from tabexplorer.titlebar import _StatusButton
        button = _StatusButton(None)
        button.set_status_tip(worktime_report.clock_tooltip(worktime.WorkTimeData(), moment('08:30')))
        self.addCleanup(button.deleteLater)
        for _ in range(2):
            QApplication.sendEvent(button, QEvent(QEvent.Enter))
            card = button._card
            self.assertTrue(card.isVisible())
            QApplication.sendEvent(button, QEvent(QEvent.Leave))
            self.assertFalse(card.isVisible())

    def test_status_card_is_reused_until_layout_changes(self):
        """悬停和数值刷新复用同一张卡片；隐藏期间的更新在下次悬停时显示，且尺寸与新建的卡片一致。"""
        from PyQt5.QtCore import QEvent
        from PyQt5.QtWidgets import QLabel, QProgressBar
        from tabexplorer.status_tip import StatusTip
        from tabexplorer.titlebar import _StatusButton, _StatusCard

        def tip(cpu, hint='提示', **extra):
            return StatusTip(f'{cpu}%', 'CPU', (('内存', f'{cpu}%'),), cpu * 10, hint=hint, **extra)

        def texts():
            return [label.text() for label in button._card.findChildren(QLabel)]

        button = _StatusButton(None)
        self.addCleanup(button.deleteLater)
        button.set_status_tip(tip(5))
        QApplication.sendEvent(button, QEvent(QEvent.Enter))
        card = button._card
        button.set_status_tip(tip(42))
        self.assertIs(button._card, card)
        self.assertEqual(texts(), ['42%', 'CPU', '内存', '42%', '提示'])
        self.assertEqual(card.findChild(QProgressBar).value(), 420)

        QApplication.sendEvent(button, QEvent(QEvent.Leave))
        button.set_status_tip(tip(7, hint='很长的提示' * 20))
        self.assertFalse(card.isVisible())
        QApplication.sendEvent(button, QEvent(QEvent.Enter))
        self.assertIs(button._card, card)
        for hint in ('很长的提示' * 20, '提示'):
            button.set_status_tip(tip(7, hint=hint))
            fresh = _StatusCard(None, tip(7, hint=hint))
            self.addCleanup(fresh.deleteLater)
            self.assertEqual(card.size(), fresh.size())

        button.set_status_tip(tip(96, critical=True))
        self.assertIsNot(button._card, card)
        self.assertTrue(button._card.isVisible())
        self.assertFalse(card.isVisible())
        button.set_status_tip(None)
        self.assertFalse(button._card.isVisible())

    def test_title_and_hover_follow_clock_and_agent(self):
        from tabexplorer.titlebar import _StatusButton
        from tabexplorer.worktime_mixin import WorkTimeMixin
        host = WorkTimeMixin()
        host.worktime_button = _StatusButton(None)
        self.addCleanup(host.worktime_button.deleteLater)
        host._worktime_store = self.store
        host._worktime_signature = host._worktime_data = None
        self.store.update(lambda data: data.raw.update(enabled=True))
        self.store.observe([moment('08:30')])
        with patch.object(worktime, 'find_agent', return_value=1) as agent, patch.object(worktime, 'beijing_now') as now:
            for time_text, title in [('15:00', '17:00'), ('16:18', '还剩 42 分钟'),
                                     ('17:00', '已达标'), ('17:36', '加班 36 分钟')]:
                now.return_value = moment(time_text)
                host._update_worktime_button()
                self.assertEqual(host.worktime_button.text(), '')
                lines = host.worktime_button.accessibleDescription().splitlines()
                self.assertEqual(lines[0], title)
                if time_text == '15:00':
                    self.assertEqual(lines[1:5], ['预计下班', '到岗 08:30', '已工作 6 小时', '核心时段 进行中'])
            self.assertIn('已工作 8 小时 36 分', lines)
            self.assertNotIn('本周', host.worktime_button.accessibleDescription())
            self.assertNotIn('本月', host.worktime_button.accessibleDescription())
            agent.return_value = 0
            host._update_worktime_button()
            self.assertEqual(host.worktime_button.text(), '')
            self.assertIn('记录已停止', host.worktime_button.accessibleDescription())

    def test_switch_hides_entries_stops_agent_and_restores(self):
        from PyQt5.QtWidgets import QAction, QToolButton
        from tabexplorer.worktime_mixin import WorkTimeMixin

        class Host(WorkTimeMixin):
            pass

        host = Host()
        host.config = {'enable_worktime': False}
        host.worktime_button = QToolButton()
        host.worktime_action, host.worktime_month_action = QAction(None), QAction(None)
        self.addCleanup(host.worktime_button.deleteLater)
        with patch.object(Host, '_start_worktime') as start:
            host.apply_worktime_config()
            start.assert_not_called()
        self.assertFalse(host.worktime_action.isVisible())
        with patch('tabexplorer.worktime_dialog.WorkTimeDialog') as dialog:
            host.show_worktime()
        dialog.assert_not_called()
        host.config['enable_worktime'] = True
        with patch.object(Host, '_start_worktime') as start:
            host.apply_worktime_config()
            start.assert_called_once_with()
        self.assertTrue(host.worktime_action.isVisible())
        from PyQt5.QtCore import QTimer
        host._worktime_timer = QTimer()
        host._worktime_timer.start(15000)
        host.config['enable_worktime'] = False
        with patch.object(worktime, 'stop_agent') as stop, \
                patch.object(worktime, 'startup_shortcut_path', return_value=str(self.root / 'none.lnk')):
            host.apply_worktime_config()
            time.sleep(0.2)
        stop.assert_called_once_with()
        self.assertFalse(host._worktime_timer.isActive())
        self.assertFalse(host.worktime_month_action.isVisible())


class WorkTimeAgentProcessTests(StoreCase):
    def test_real_process_records_answers_quit_and_stays_single(self):
        """真实启动后台进程：能找到隐藏窗口、第二个实例直接退出、收到通知后正常结束。"""
        config = self.root / 'TabEx_config'
        config.mkdir()
        (config / 'worktime.json').write_text(json.dumps({'enabled': True}), encoding='utf-8')
        environment = dict(os.environ, TABEX_DATA_DIR=str(self.root))
        command = [sys.executable, str(ROOT / 'TabEx.py'), worktime.AGENT_ARGUMENT]
        process = subprocess.Popen(command, cwd=ROOT, env=environment)
        self.addCleanup(lambda: process.poll() is None and process.kill())
        deadline = time.monotonic() + 40
        while not worktime.find_agent(str(self.root)) and time.monotonic() < deadline and process.poll() is None:
            time.sleep(0.1)
        self.assertTrue(worktime.find_agent(str(self.root)))
        self.assertEqual(os.path.normcase(worktime.agent_executable(str(self.root))),
                         os.path.normcase(sys.executable))
        self.assertEqual(subprocess.run(command, cwd=ROOT, env=environment, timeout=40).returncode, 0)
        time.sleep(1)
        self.assertTrue(worktime.stop_agent(str(self.root), timeout=20))
        self.assertEqual(process.wait(5), 0)
        self.assertFalse(worktime.find_agent(str(self.root)))


class WorkTimeEnableTests(StoreCase):
    def test_enable_and_disable_manage_shortcut_agent_and_keep_history(self):
        shortcut = self.root / worktime.STARTUP_SHORTCUT
        self.store.observe([moment('08:30')])
        with patch.object(worktime, 'startup_shortcut_path', return_value=str(shortcut)), \
                patch.object(worktime, 'launch_agent') as launch, patch.object(worktime, 'stop_agent') as stop:
            self.assertTrue(worktime.set_enabled(self.store, True).enabled)
            launch.assert_called_once_with()
            from win32com.client import Dispatch
            self.assertIn(worktime.AGENT_ARGUMENT, Dispatch('WScript.Shell').CreateShortCut(str(shortcut)).Arguments)
            self.assertFalse(worktime.set_enabled(self.store, False).enabled)
            stop.assert_called_once_with()
        self.assertFalse(shortcut.exists())
        self.assertIsNotNone(self.store.load().record(MONDAY))


    def test_outdated_agent_is_replaced_and_current_one_is_kept(self):
        with patch.object(worktime, 'startup_shortcut_path', return_value=str(self.root)), \
                patch.object(worktime.os.path, 'isfile', return_value=True), \
                patch('tabexplorer.system.read_shortcut_target', return_value=str(self.root)), \
                patch.object(worktime, 'agent_build', return_value='new'), \
                patch.object(worktime, 'find_agent', return_value=1), \
                patch.object(worktime, 'write_autostart') as autostart, \
                patch.object(worktime, 'launch_agent'), patch.object(worktime, 'stop_agent') as stop:
            worktime.ensure_running(self.store)
            stop.assert_called_once_with()
            self.store.update(lambda data: data.raw.update(agent='new'))
            worktime.ensure_running(self.store)
            stop.assert_called_once_with()
            autostart.assert_called_once_with()


class WorkTimeDialogTests(QtCase):
    def test_group_leave_uses_same_type_and_does_not_create_times(self):
        from PyQt5.QtWidgets import QPushButton
        from tabexplorer.worktime_attendance import AttendanceDialog
        from tabexplorer.worktime_dialog import DayEditor
        friday = MONDAY - timedelta(days=3)
        self.store.observe([moment('08:30', friday), moment('17:00', friday)])
        dialog = AttendanceDialog(None, self.store, clock=lambda: moment('09:00', MONDAY + timedelta(days=2)))
        self.addCleanup(dialog.deleteLater)

        def save(editor):
            editor.leave_type_combo.setCurrentIndex(editor.leave_type_combo.findData('annual'))
            editor._save()
            return editor.result()

        with patch.object(DayEditor, 'exec_', save):
            dialog.scroll.widget().findChildren(QPushButton)[0].click()
        data = self.store.load()
        self.assertEqual(dialog.groups, [])
        self.assertEqual(data.leave_by_type([MONDAY, MONDAY + timedelta(days=1)]), {'annual': 960})
        self.assertEqual(data.manual(MONDAY), (None, None))

    def test_minor_gap_has_no_leave_action_in_attendance(self):
        from PyQt5.QtWidgets import QPushButton
        from tabexplorer.worktime_attendance import AttendanceDialog
        self.store.observe([moment('08:30'), moment('16:56')])
        dialog = AttendanceDialog(None, self.store, clock=lambda: moment('09:00', MONDAY + timedelta(days=1)))
        self.addCleanup(dialog.deleteLater)
        self.assertEqual([button.text() for button in dialog.scroll.widget().findChildren(QPushButton)], ['已处理'])

    def test_finish_today_freezes_last_until_resumed_and_rolls_over(self):
        self.store.update(lambda data: data.raw.update(enabled=True))
        self.store.observe([moment('08:30')])
        dialog = self.dialog(moment('15:00'))
        dialog.finish_button.click()
        self.assertIn('15:00–16:00', dialog.rule_label.text())
        self.assertIn('工时不足', dialog.today_status.text())
        self.assertIn('核', dialog.legend.text())
        self.assertIn('15:00–16:00', dialog.calendar.rows[MONDAY].cells[-1])
        self.store.observe([moment('22:05')])
        self.assertEqual(self.store.load().record(MONDAY).last, moment('15:00'))
        dialog.finish_button.click()
        self.store.observe([moment('17:00')])
        self.assertEqual(self.store.load().record(MONDAY).last, moment('17:00'))
        self.store.update(lambda data: data.finish_today(moment('17:01')))
        tuesday = MONDAY + timedelta(days=1)
        self.store.observe([moment('22:05'), moment('08:00', tuesday)])
        self.assertEqual(self.store.load().record(tuesday).first, moment('08:00', tuesday))
        self.assertEqual(self.store.load().record(MONDAY).last, moment('17:01'))

    def test_full_leave_in_editor_does_not_save_default_work_times(self):
        from tabexplorer.worktime_dialog import DayEditor
        data = worktime.WorkTimeData()
        editor = DayEditor(None, data, NEXT_WEEK, MONDAY)
        self.addCleanup(editor.deleteLater)
        editor.leave_spin.setValue(8)
        self.assertTrue(editor.full_check.isChecked())
        self.assertFalse(editor.first_edit.isEnabled())
        editor._save()
        data.edit(*editor.values)
        self.assertEqual(data.manual(MONDAY), (None, None))
        self.assertIsNone(data.record(MONDAY))
        self.assertTrue(data.full_day(MONDAY))

    def register_full_leave(self, dialog):
        from tabexplorer.worktime_dialog import DayEditor

        def save(editor):
            self.assertTrue(editor.full_check.isChecked())
            editor.leave_type_combo.setCurrentIndex(editor.leave_type_combo.findData('annual'))
            editor._save()
            return editor.result()

        with patch.object(DayEditor, 'exec_', save):
            dialog.off_button.click()

    def dialog(self, now):
        from tabexplorer.worktime_dialog import WorkTimeDialog
        dialog = WorkTimeDialog(None, self.store, clock=lambda: now)
        self.addCleanup(dialog.deleteLater)
        return dialog

    def test_today_card_and_month_navigation(self):
        self.store.update(lambda data: data.raw.update(enabled=True))
        self.store.observe([moment('08:31'), moment('08:30', date(2026, 11, 30)), moment('17:30', date(2026, 11, 30))])
        dialog = self.dialog(moment('15:00'))
        self.assertEqual({key: label.text() for key, label in dialog.metrics.items()},
                         {'first': '08:31', 'leave': '17:01', 'remaining': '2 小时 1 分'})
        self.assertTrue(dialog.welcome.isHidden())
        self.assertTrue(dialog.next_button.isEnabled())
        dialog.move_month(-1)
        self.assertEqual(dialog.summary_label.text(), '记录 1 天')
        item = dialog.table.topLevelItem(0)
        self.assertEqual([item.text(column) for column in range(6)],
                         ['11-30  周一', '08:30', '17:00', '17:30', '8 小时 30 分', '达标'])
        self.assertEqual(dialog.calendar.selectedDate().toPyDate(), date(2026, 11, 30))
        self.assertTrue(dialog.today_button.isEnabled())
        dialog.today_button.click()
        self.assertEqual(dialog.month_label.text(), '2026-12')
        self.assertEqual(dialog.calendar.selectedDate().toPyDate(), worktime.work_date(moment('15:00')))
        self.assertFalse(dialog.today_button.isEnabled())

    def test_clicking_a_calendar_day_shows_its_hours(self):
        from PyQt5.QtCore import QDate
        self.store.observe([moment('08:30', date(2026, 12, 22)), moment('17:30', date(2026, 12, 22)),
                            moment('08:30', date(2026, 11, 30))])
        dialog = self.dialog(moment('15:00'))
        dialog.calendar.setSelectedDate(QDate(2026, 12, 22))
        self.assertEqual([value.text() for _title, value in dialog.details],
                         ['08:30', '17:00', '17:30', '8 小时 30 分', '达标', '', ''])
        dialog.calendar.setSelectedDate(QDate(2026, 12, 20))
        self.assertFalse(dialog.detail_empty.isHidden())
        dialog.calendar.setSelectedDate(QDate(2026, 12, 21))
        self.assertEqual([dialog.details[index][1].text() for index in (4, 5)], ['无记录', '8 小时'])
        self.register_full_leave(dialog)
        self.assertTrue(self.store.load().full_day(date(2026, 12, 21)))
        self.assertEqual(dialog.details[4][1].text(), '全天请假')
        dialog.calendar.setSelectedDate(QDate(2026, 11, 30))
        self.assertEqual(dialog.month_label.text(), '2026-11')
        self.assertEqual(dialog.details[0][1].text(), '08:30')

    def test_upcoming_holidays_can_be_viewed_and_leave_planned(self):
        from PyQt5.QtCore import QDate
        self.store.observe([moment('08:30')])
        dialog = self.dialog(moment('15:00'))
        dialog.move_month(1)
        self.assertEqual(dialog.month_label.text(), '2027-01')
        self.assertIn('元旦', dialog.detail_type.text())
        self.assertFalse(dialog.detail_button.isEnabled())
        self.assertFalse(dialog.month_button.isEnabled())
        dialog.calendar.setSelectedDate(QDate(2027, 1, 31))
        self.assertEqual(dialog.detail_type.text(), '调休上班')
        with patch('tabexplorer.worktime_dialog.DayEditor') as editor:
            dialog.edit_day(date(2027, 1, 31))
        editor.assert_not_called()
        dialog.calendar.setSelectedDate(QDate(2027, 1, 4))
        self.register_full_leave(dialog)
        self.assertTrue(self.store.load().full_day(date(2027, 1, 4)))
        self.assertEqual(dialog.month_label.text(), '2027-01')

    def test_settings_keep_default_folder_relative_to_program(self):
        from tabexplorer.worktime_dialog import WorkTimeSettingsDialog
        default = worktime_report.default_folder(self.store)
        dialog = WorkTimeSettingsDialog(None, self.store.load(), default)
        self.addCleanup(dialog.deleteLater)
        self.assertEqual(dialog.export(), {'html': True, 'txt': True, 'folder': ''})
        dialog.folder_edit.setText(str(self.root / 'x'))
        dialog.txt_check.setChecked(False)
        self.assertEqual(dialog.export(), {'html': True, 'txt': False, 'folder': str(self.root / 'x')})

    def test_editor_validates_and_saves_only_real_corrections(self):
        from tabexplorer.worktime_dialog import DayEditor
        from PyQt5.QtCore import QTime
        data = self.store.observe([moment('08:31:20'), moment('17:30')])
        editor = DayEditor(None, data, NEXT_WEEK, MONDAY)
        self.addCleanup(editor.deleteLater)
        editor.note_edit.setText('x')
        editor._save()
        self.assertEqual(editor.values, (MONDAY, None, None, 'x', '', 0, ''))
        self.assertFalse(editor.leave_type_combo.isEnabled())
        editor.leave_spin.setValue(2)
        self.assertTrue(editor.leave_type_combo.isEnabled())
        editor.leave_type_combo.setCurrentIndex(editor.leave_type_combo.findData('sick'))
        editor._save()
        self.assertEqual(editor.values[-2:], (120, 'sick'))
        editor.values = None
        editor.last_check.setChecked(True)
        editor.last_edit.setTime(QTime(8, 0))
        editor._save()
        self.assertIsNone(editor.values)
        self.assertFalse(editor.error_label.isHidden())
        editor.last_edit.setTime(QTime(0, 30))
        editor._save()
        self.assertEqual(editor.values[2], moment('00:30', MONDAY + timedelta(days=1)))

    def test_first_use_shows_start_button_and_reports_failure(self):
        dialog = self.dialog(moment('09:00'))
        self.assertFalse(dialog.welcome.isHidden())
        with patch.object(worktime, 'set_enabled', side_effect=OSError('denied')), \
                patch('tabexplorer.worktime_dialog.QMessageBox.warning') as warning:
            dialog.start_button.click()
        warning.assert_called_once()
        self.assertFalse(dialog.welcome.isHidden())


if __name__ == '__main__':
    unittest.main()
