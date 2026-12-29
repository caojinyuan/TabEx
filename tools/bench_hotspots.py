"""Micro-benchmarks for the pure-Python compute paths that are candidates for a native extension.

    python -X utf8 tools/bench_hotspots.py [--json out.json]

Each benchmark runs the production function on synthetic input sized like a realistic worst case
and reports the median of several runs.
"""

import argparse
import json
from pathlib import Path
import random
import statistics
import sys
import tempfile
import threading
import time

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))


def _median_ms(function, repeat=5):
    samples = []
    for _ in range(repeat):
        started = time.perf_counter()
        function()
        samples.append((time.perf_counter() - started) * 1000)
    return round(statistics.median(samples), 2)


def _scroll_frames(height=1400, shift=180, seed=7):
    """Row signatures as _row_signatures produces them: 112-byte rows (160 px RGB32 minus edges)."""
    rng = random.Random(seed)
    document = [bytes(rng.getrandbits(8) for _ in range(112)) for _ in range(height + shift)]
    for y in range(0, len(document), 37):
        document[y] = b'\xff' * 112  # repeated separators, as in real pages
    return tuple(document[:height]), tuple(document[shift:shift + height])


def _srec_file(directory, records=1000):
    lines = []
    for index in range(records):
        payload = bytes((index + n) & 0xff for n in range(32))
        address = (0x08000000 + index * 32).to_bytes(4, 'big')
        body = bytes([len(payload) + 5]) + address + payload
        checksum = (~sum(body)) & 0xff
        lines.append('S3' + (body + bytes([checksum])).hex().upper())
    path = Path(directory) / 'image.s19'
    path.write_text('\n'.join(lines) + '\n', encoding='ascii')
    return path


def _tree(directory, files=3000):
    root = Path(directory)
    for side in ('left', 'right'):
        for index in range(files):
            folder = root / side / f'd{index % 40}'
            folder.mkdir(parents=True, exist_ok=True)
            content = f'{index}\n'.encode() * 16
            if side == 'right' and index % 97 == 0:
                content += b'changed'
            (folder / f'f{index}.txt').write_bytes(content)
    return root / 'left', root / 'right'


def run():
    from tabexplorer import scroll_capture, firmware_preview, fileops
    results = {}
    previous, current = _scroll_frames()
    results['scroll_vertical_shift'] = _median_ms(lambda: scroll_capture._vertical_shift(previous, current))

    with tempfile.TemporaryDirectory(prefix='tabex-bench-') as temporary:
        srec = _srec_file(temporary)
        results['firmware_read_records_1000'] = _median_ms(lambda: firmware_preview.read_records(srec, True))
        left, right = _tree(temporary)
        cancel = threading.Event()
        rows = []
        results['compare_directories_3000'] = _median_ms(
            lambda: (rows.clear(), fileops._compare_directories(str(left), str(right), cancel, rows.append)), 3)
        results['compare_directories_3000_rows'] = len(rows)
    return results


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--json', type=Path)
    options = parser.parse_args()
    results = run()
    text = json.dumps(results, indent=2)
    print(text)
    if options.json:
        options.json.write_text(text, encoding='utf-8')


if __name__ == '__main__':
    main()
