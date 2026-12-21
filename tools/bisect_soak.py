"""Run a short lifecycle soak against older commits (via git worktree) and compare memory slopes.

    python tools/bisect_soak.py <commit> [<commit> ...] [--cycles 50]
"""

import argparse
import json
from pathlib import Path
import shutil
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]
PYTHON = ROOT / '.venv' / 'python-3.13.13' / 'python.exe'
LIMITS = {'commit_mb': 4096, 'handles': 4096, 'gdi_objects': 1024, 'user_objects': 1024, 'python_threads': 64,
          'dialogs': 64, 'heartbeat_p95_ms': 100000, 'heartbeat_p99_ms': 100000, 'heartbeat_max_ms': 100000}


def run(commit, cycles, settle):
    work = ROOT / 'artifacts' / f'wt-{commit}'
    if work.exists():
        subprocess.run(['git', 'worktree', 'remove', '--force', str(work)], cwd=ROOT, check=False)
    subprocess.run(['git', 'worktree', 'add', '--detach', str(work), commit], cwd=ROOT, check=True,
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    report = ROOT / 'artifacts' / f'bisect-{commit}.json'
    limits = ROOT / 'artifacts' / 'bisect-limits.json'
    limits.write_text(json.dumps(LIMITS), encoding='utf-8')
    try:
        arguments = [str(PYTHON), '-s', '-X', 'utf8', 'tools/validate_runtime.py', '--scenario', 'lifecycle',
                     '--cycles', str(cycles), '--seconds', '30', '--report', str(report)]
        help_text = subprocess.run([str(PYTHON), 'tools/validate_runtime.py', '--help'], cwd=work,
                                   capture_output=True, text=True).stdout
        for option, value in (('--warmup', '5'), ('--settle', str(settle)), ('--limits', str(limits))):
            if option in help_text:
                arguments += [option, value]
        subprocess.run(arguments, cwd=work, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=7200)
    finally:
        subprocess.run(['git', 'worktree', 'remove', '--force', str(work)], cwd=ROOT, check=False)
        if work.exists():
            shutil.rmtree(work, ignore_errors=True)
    data = json.loads(report.read_text(encoding='utf-8'))
    samples = data.get('samples', [])
    commit_mb = [sample['commit_mb'] for sample in samples]
    elapsed = [sample['elapsed_s'] for sample in samples]
    tail = max(5, len(samples) // 3)
    late = (commit_mb[-1] - commit_mb[-tail]) / max(1, tail - 1) if len(samples) > tail else None
    per_min = ((commit_mb[-1] - commit_mb[-tail]) / max(1e-9, (elapsed[-1] - elapsed[-tail]) / 60)
               if len(samples) > tail else None)
    return {'commit': commit, 'ok': data.get('ok'), 'error': data.get('error'), 'cycles': data.get('cycles'),
            'first_last': (commit_mb[0], commit_mb[-1]) if commit_mb else None,
            'late_mb_per_cycle': round(late, 3) if late is not None else None,
            'late_mb_per_min': round(per_min, 3) if per_min is not None else None,
            'sec_per_cycle': round(elapsed[-1] / max(1, len(elapsed) - 1), 2) if elapsed else None}


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('commits', nargs='+')
    parser.add_argument('--cycles', type=int, default=50)
    parser.add_argument('--settle', type=float, default=2)
    options = parser.parse_args()
    for commit in options.commits:
        print(json.dumps(run(commit, options.cycles, options.settle)), flush=True)


if __name__ == '__main__':
    sys.exit(main())
