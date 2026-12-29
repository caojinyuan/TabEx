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

from tabexplorer import i18n, worktime, worktime_holidays, worktime_report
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
                                   'total_minutes': 900, 'extra_minutes': 60})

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


class QtCase(StoreCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        super().setUp()
        self.addCleanup(i18n._set_app_language, i18n._app_language)
        i18n._set_app_language('zh')


class WorkTimeAgentTests(QtCase):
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
        item = dialog.table.topLevelItem(0)
        self.assertEqual([item.text(column) for column in range(6)],
                         ['11-30  周一', '08:30', '17:00', '17:30', '8 小时 30 分', '达标'])
        self.assertEqual(dialog.calendar.selectedDate().toPyDate(), date(2026, 11, 30))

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
        dialog.off_button.click()
        self.assertEqual(self.store.load().kind(date(2026, 12, 21)), worktime.OFF)
        self.assertEqual(dialog.details[4][1].text(), '休假')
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
        dialog.off_button.click()
        self.assertEqual(self.store.load().day_type(date(2027, 1, 4)), worktime.OFF)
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
        self.assertEqual(editor.values, (MONDAY, None, None, 'x', ''))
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
