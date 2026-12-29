"""Measure TabEx source startup in an isolated data directory.

Reports interpreter-level import time and a cProfile of MainWindow construction up to
the first shown frame, without touching personal configuration.

    python -X utf8 tools/profile_startup.py [--runs 3] [--top 30]
"""

import argparse
import cProfile
import io
import json
import os
from pathlib import Path
import pstats
import statistics
import subprocess
import sys
import tempfile
import time


ROOT = Path(__file__).resolve().parents[1]


def _isolated_environment(temporary):
    data = Path(temporary) / 'data'
    (data / 'TabEx_config').mkdir(parents=True)
    (data / 'TabEx_config' / 'config.json').write_text(json.dumps({
        'enable_explorer_monitor': False, 'auto_update_check': False,
        'enable_cache_tabs': True, 'cached_tabs': [{'path': str(data)}], 'pinned_tabs': [],
    }), encoding='utf-8')
    return dict(os.environ, TABEX_DATA_DIR=str(data), LOCALAPPDATA=str(Path(temporary) / 'local'),
                TABEX_COMPONENTS_DIR=str(Path(temporary) / 'components'), PYTHONUTF8='1')


def child(top):
    started = time.perf_counter()
    sys.path.insert(0, str(ROOT))
    import TabEx  # noqa: F401  (activates optional component paths like the real entry point)
    from PyQt5.QtCore import Qt, QTimer
    from PyQt5.QtWidgets import QApplication
    profiler = cProfile.Profile()
    profiler.enable()
    from tabexplorer import theme
    from tabexplorer.shellview import _ieb_keyboard_filter
    from tabexplorer.mainwindow import MainWindow
    imported = time.perf_counter()
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    app = QApplication(sys.argv[:1])
    app_font = theme.ui_font(theme.UI_FONT_POINT_SIZE)
    app.setFont(theme.boot_font(app_font.pointSizeF()))
    app.installNativeEventFilter(_ieb_keyboard_filter)
    window = MainWindow()
    created = time.perf_counter()
    window.showMaximized()
    app.processEvents()
    shown = time.perf_counter()
    theme.apply_deferred_ui_font(window, app_font)
    app.processEvents()
    settled = time.perf_counter()
    profiler.disable()
    result = {'import_ms': round((imported - started) * 1000, 1),
              'construct_ms': round((created - imported) * 1000, 1),
              'show_ms': round((shown - created) * 1000, 1),
              'total_ms': round((shown - started) * 1000, 1),
              'font_settled_ms': round((settled - started) * 1000, 1)}
    if top:
        buffer = io.StringIO()
        pstats.Stats(profiler, stream=buffer).sort_stats('cumulative').print_stats(top)
        result['profile'] = buffer.getvalue()
    QTimer.singleShot(0, window.close)
    QTimer.singleShot(50, app.quit)
    app.exec_()
    print('PROFILE_RESULT ' + json.dumps(result), flush=True)
    os._exit(0)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--runs', type=int, default=3)
    parser.add_argument('--top', type=int, default=0, help='print cProfile top-N for the last run')
    parser.add_argument('--child', action='store_true', help=argparse.SUPPRESS)
    options = parser.parse_args()
    if options.child:
        child(options.top)
        return
    results = []
    for index in range(options.runs):
        with tempfile.TemporaryDirectory(prefix='tabex-profile-') as temporary:
            top = options.top if index == options.runs - 1 else 0
            completed = subprocess.run(
                [sys.executable, '-X', 'utf8', __file__, '--child', '--top', str(top)],
                cwd=ROOT, env=_isolated_environment(temporary), capture_output=True,
                text=True, encoding='utf-8', errors='replace', timeout=120)
            line = next((item for item in completed.stdout.splitlines() if item.startswith('PROFILE_RESULT ')), None)
            if line is None:
                raise RuntimeError(completed.stdout[-4000:] + completed.stderr[-4000:])
            results.append(json.loads(line[len('PROFILE_RESULT '):]))
    if options.top and 'profile' in results[-1]:
        print(results[-1].pop('profile'))
    for item in results:
        item.pop('profile', None)
    summary = {key: statistics.median(item[key] for item in results)
               for key in ('import_ms', 'construct_ms', 'show_ms', 'total_ms', 'font_settled_ms')}
    print(json.dumps({'runs': results, 'median': summary}, indent=2))


if __name__ == '__main__':
    main()
