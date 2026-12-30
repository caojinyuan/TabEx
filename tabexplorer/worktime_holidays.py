"""法定节假日与调休安排；不依赖 Qt。

内置数据来自国务院办公厅通知（每年 11 月前后公布次年安排）：
  2026  https://www.gov.cn/zhengce/zhengceku/202511/content_7047091.htm
  2027  https://www.gov.cn/zhengce/zhengceku/202611/content_7085102.htm
后续年份由后台进程从公开数据下载到工时数据目录的 holidays.json，只下载，不上传任何内容。
"""

from datetime import date, datetime, timedelta
import json
import os
from typing import NamedTuple

from .debuglog import debug_print
from .json_store import atomic_write_bytes

FILE_NAME = 'holidays.json'
SOURCES = ('https://raw.githubusercontent.com/NateScarlet/holiday-cn/master/{}.json',
           'https://cdn.jsdelivr.net/gh/NateScarlet/holiday-cn@master/{}.json')
CHECK_INTERVAL = timedelta(days=7)
PENDING_INTERVAL = timedelta(days=1)  # 已到公布季但还没拿到次年安排时每天查一次

PUBLISH_MONTH = 10  # 从这个月起开始查询次年安排
MAX_BYTES = 64 * 1024

# 年份: (名称, 放假首日, 放假末日, 调休上班日...)
_BUILTIN = {
    2026: (('元旦', '01-01', '01-03', '01-04'), ('春节', '02-15', '02-23', '02-14', '02-28'),
           ('清明节', '04-04', '04-06'), ('劳动节', '05-01', '05-05', '05-09'), ('端午节', '06-19', '06-21'),
           ('中秋节', '09-25', '09-27'), ('国庆节', '10-01', '10-07', '09-20', '10-10')),
    2027: (('元旦', '01-01', '01-03'), ('春节', '02-05', '02-13', '01-31', '02-14'),
           ('清明节', '04-03', '04-05'), ('劳动节', '05-01', '05-05', '05-08'), ('端午节', '06-09', '06-09'),
           ('中秋节', '09-15', '09-15'), ('国庆节', '10-01', '10-07', '09-26', '10-09')),
}


class Holiday(NamedTuple):
    name: str
    off: bool  # True 放假，False 调休上班


def _builtin_days(year):
    days = {}
    for name, first, last, *work in _BUILTIN[year]:
        day, end = (date.fromisoformat(f'{year}-{text}') for text in (first, last))
        while day <= end:
            days[day] = Holiday(name, True)
            day += timedelta(days=1)
        days.update((date.fromisoformat(f'{year}-{text}'), Holiday(name, False)) for text in work)
    return days


class HolidayCalendar:
    def __init__(self, years=None):
        """years 为下载的 {年份: {日期: Holiday}}；已有内置数据（来自国务院通知）的年份以内置为准。"""
        self.years = dict(years or {})
        official = {}
        for year in _BUILTIN:
            builtin = official[year] = _builtin_days(year)
            if year in self.years and _own_days(self.years[year], year) != builtin:
                debug_print(f'[WorkTime] downloaded holidays of {year} differ from the official schedule; ignored')
            self.years[year] = {**{day: item for day, item in self.years.get(year, {}).items() if day.year != year},
                                **builtin}
        self._days = {day: item for year in sorted(self.years) for day, item in self.years[year].items()
                      if day.year not in official}
        for days in official.values():
            self._days.update(days)

    def get(self, day):
        return self._days.get(day)

    @property
    def last_year(self):
        return max(self.years)


def _own_days(days, year):
    """只取属于该年的日期；下载数据可能包含上一年年末的调休。"""
    return {day: item for day, item in days.items() if day.year == year}


def parse_year(year, items):
    """校验 [(日期, 名称, 是否放假)]；尚未公布或内容不合理时返回 None。"""
    days = {}
    try:
        for text, name, off in items:
            day = date.fromisoformat(text)
            if (day.year not in (year - 1, year) or not isinstance(off, bool)
                    or not isinstance(name, str) or not 0 < len(name) <= 20
                    or (not off and day.weekday() < 5)):  # 调休上班只会安排在周末
                return None
            days[day] = Holiday(name, off)
    except (TypeError, ValueError):
        return None
    return days if 7 <= sum(item.off for item in days.values()) <= 60 else None


def _read(path):
    try:
        with open(path, 'r', encoding='utf-8') as source:
            data = json.load(source)
    except (OSError, ValueError):
        return {}
    return data if isinstance(data, dict) else {}


def load(path):
    """内置数据加上已下载的年份；文件缺失或损坏时只用内置数据。"""
    years = {}
    saved = _read(path).get('years')
    for key, items in (saved.items() if isinstance(saved, dict) else ()):
        if key.isdecimal() and isinstance(items, list):
            days = parse_year(int(key), items)
            if days:
                years[int(key)] = days
    return HolidayCalendar(years)


def update_due(path, now):
    """平时每周查一次；10 月起还没拿到次年安排时每天查一次，公布后尽快更新。"""
    data = _read(path)
    saved = data.get('years')
    waiting = (now.month >= PUBLISH_MONTH and now.year + 1 not in _BUILTIN
               and str(now.year + 1) not in (saved if isinstance(saved, dict) else {}))
    try:
        checked = datetime.fromisoformat(data.get('checked'))
        return not timedelta() <= now - checked < (PENDING_INTERVAL if waiting else CHECK_INTERVAL)
    except (TypeError, ValueError):
        return True


def _download(year, timeout=20):
    """返回该年的条目列表；尚未公布（404）返回 None，网络失败抛出 OSError。"""
    import urllib.error
    import urllib.request
    failure = None
    for source in SOURCES:
        request = urllib.request.Request(source.format(year), headers={'User-Agent': 'TabEx'})
        try:
            with urllib.request.urlopen(request, timeout=timeout) as response:
                content = response.read(MAX_BYTES + 1)
            if len(content) > MAX_BYTES:
                raise ValueError('response is too large')
            return [(item['date'], item['name'], item['isOffDay']) for item in json.loads(content)['days']]
        except urllib.error.HTTPError as error:
            if error.code == 404:
                return None
            failure = error
        except (OSError, ValueError, KeyError, TypeError) as error:
            failure = error
    raise OSError(f'cannot download holidays of {year}: {failure}')


def update(path, now, download=_download):
    """下载今年和（10 月起）次年的安排并保存；失败时保留原有数据，下次再试。"""
    wanted = [now.year] + ([now.year + 1] if now.month >= PUBLISH_MONTH else [])
    saved = _read(path).get('years')
    years = dict(saved) if isinstance(saved, dict) else {}
    try:
        for year in wanted:
            items = download(year)
            if items and parse_year(year, items):
                years[str(year)] = [list(item) for item in items]
        content = json.dumps({'checked': now.isoformat(), 'years': years}, ensure_ascii=False, indent=1)
        os.makedirs(os.path.dirname(path), exist_ok=True)
        atomic_write_bytes(path, content.encode('utf-8'))
        return True
    except OSError as error:
        debug_print(f'[WorkTime] holiday update failed: {error}')
        return False
