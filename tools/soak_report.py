"""Summarise lifecycle soak reports: per-cycle memory slope, handles and verdict.

    python tools/soak_report.py artifacts/soak_3h.json artifacts/soak-v455.json
"""

import json
import sys


def summarise(path):
    data = json.load(open(path, encoding='utf-8'))
    samples = data.get('resources') or data.get('samples') or []
    commit = [sample.get('commit_mb', 0) for sample in samples]
    handles = [sample.get('handles', 0) for sample in samples]
    times = [sample.get('elapsed_s', 0) for sample in samples]
    # 旧报告没有 cycle 字段时按采样序号近似（未抽稀的报告里两者一致）
    cycles = [sample.get('cycle', index) for index, sample in enumerate(samples)]

    def window(keys, start, end):
        """落在 [start, end] 内的首尾两个采样；窗口内不足两个采样时返回 None。"""
        points = [index for index, key in enumerate(keys) if start <= key <= end]
        return (points[0], points[-1]) if len(points) >= 2 else None

    def per_minute(start_s, end_s):
        span = window(times, start_s, end_s)
        if span is None:
            return None
        first, last = span
        return round((commit[last] - commit[first]) / max(1e-9, (times[last] - times[first]) / 60), 3)

    def per_cycle(start, end):
        span = window(cycles, start, end)
        if span is None:
            return None
        first, last = span
        return round((commit[last] - commit[first]) / max(1, cycles[last] - cycles[first]), 3)

    # 两次连续采样间隔超过 10 分钟即视为缺口（被验证器抽稀或丢弃），列出以便解释空值
    gaps = [(round(times[index - 1]), round(times[index])) for index in range(1, len(times))
            if times[index] - times[index - 1] > 600]
    measured = [index for index, cycle in enumerate(cycles) if cycle >= (data.get('warmup_cycles') or 0)]
    seconds_per_cycle = None
    if len(measured) >= 2 and cycles[measured[-1]] > cycles[measured[0]]:
        seconds_per_cycle = round((times[measured[-1]] - times[measured[0]])
                                  / (cycles[measured[-1]] - cycles[measured[0]]), 2)

    return {
        'file': path, 'ok': data.get('ok'), 'error': data.get('error'), 'cycles': data.get('cycles'),
        'samples': len(samples), 'sample_gaps_s': gaps,
        'commit_first_last': (commit[0], commit[-1]) if commit else None,
        'mb_per_cycle_10_100': per_cycle(10, 100),
        'mb_per_cycle_100_300': per_cycle(100, 300),
        'mb_per_cycle_300_end': per_cycle(300, float('inf')),
        'mb_per_min_2_10min': per_minute(120, 600),
        'mb_per_min_10_30min': per_minute(600, 1800),
        'mb_per_min_30min_end': per_minute(1800, float('inf')),
        'seconds_per_cycle': seconds_per_cycle,
        'handles_first_last': (handles[0], handles[-1]) if handles else None,
        'growth': data.get('resource_growth') or data.get('final_delta'),
    }


if __name__ == '__main__':
    for argument in sys.argv[1:]:
        print(json.dumps(summarise(argument), ensure_ascii=False))
