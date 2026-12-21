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

    def per_minute(start_s, end_s):
        points = [(t, c) for t, c in zip(times, commit) if start_s <= t <= end_s]
        if len(points) < 2:
            return None
        (t0, c0), (t1, c1) = points[0], points[-1]
        return round((c1 - c0) / max(1e-9, (t1 - t0) / 60), 3)

    def slope(series, start, end):
        end = min(end, len(series) - 1)
        return round((series[end] - series[start]) / max(1, end - start), 3) if end > start else None

    return {
        'file': path, 'ok': data.get('ok'), 'error': data.get('error'), 'cycles': data.get('cycles'),
        'samples': len(samples),
        'commit_first_last': (commit[0], commit[-1]) if commit else None,
        'mb_per_cycle_10_100': slope(commit, 10, 100),
        'mb_per_cycle_100_300': slope(commit, 100, 300),
        'mb_per_cycle_300_end': slope(commit, 300, len(commit) - 1),
        'mb_per_min_2_10min': per_minute(120, 600),
        'mb_per_min_10_30min': per_minute(600, 1800),
        'mb_per_min_30min_end': per_minute(1800, 1e9),
        'seconds_per_cycle': round(times[-1] / max(1, len(times) - 1), 2) if times else None,
        'handles_first_last': (handles[0], handles[-1]) if handles else None,
        'growth': data.get('resource_growth') or data.get('final_delta'),
    }


if __name__ == '__main__':
    for argument in sys.argv[1:]:
        print(json.dumps(summarise(argument), ensure_ascii=False))
