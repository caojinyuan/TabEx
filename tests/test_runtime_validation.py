"""Validation gates fail on measured resource/latency regressions, not only crashes."""

import unittest
import json
import os
from pathlib import Path
import tempfile
import time
import types
from unittest.mock import Mock, patch

from app_modules import app
from tabexplorer.runtime_validation import (DEFAULT_LIMITS, LatencyMetrics, RuntimeValidation,
                                           append_bounded_sample, resource_violations)



class RuntimeBudgetTests(unittest.TestCase):
    def test_resource_growth_boundary_and_missing_metrics(self):
        baseline = {'commit_mb': 80, 'handles': 600, 'gdi_objects': 90,
                    'user_objects': 120, 'python_threads': 3, 'dialogs': 1}
        current = {key: value + DEFAULT_LIMITS[key] for key, value in baseline.items()}
        self.assertEqual(resource_violations(baseline, current, DEFAULT_LIMITS), [])
        for key in baseline:
            with self.subTest(metric=key):
                excessive = dict(current)
                excessive[key] += 1
                self.assertTrue(any(key in error for error in resource_violations(
                    baseline, excessive, DEFAULT_LIMITS)))
        self.assertTrue(resource_violations(baseline, {}, DEFAULT_LIMITS))

    def test_bounded_samples_keep_even_coverage_of_whole_run(self):
        """5 小时约 870 个检查点：采样数不超过上限，且前 30 分钟仍有采样、相邻采样间隔均匀。"""
        samples = []
        for cycle in range(870):
            append_bounded_sample(samples, {'cycle': cycle, 'elapsed_s': cycle * 21.0})
        self.assertLessEqual(len(samples), 600)
        self.assertEqual(samples[0]['cycle'], 0)
        self.assertEqual(samples[-1]['cycle'], 869)
        self.assertGreaterEqual(sum(1 for s in samples if 120 <= s['elapsed_s'] <= 600), 2)
        self.assertGreaterEqual(sum(1 for s in samples if 600 <= s['elapsed_s'] <= 1800), 2)
        gaps = [b['cycle'] - a['cycle'] for a, b in zip(samples[1:], samples[2:])]
        self.assertLessEqual(max(gaps), 2)

    def test_soak_report_uses_cycle_numbers_and_reports_gaps(self):
        """抽稀后采样序号与轮次不一致：每轮斜率和每轮耗时按轮次算，超过 10 分钟的缺口会列出。"""
        import importlib.util
        spec = importlib.util.spec_from_file_location(
            'soak_report', Path(__file__).resolve().parents[1] / 'tools' / 'soak_report.py')
        soak_report = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(soak_report)
        samples = [{'cycle': 0, 'elapsed_s': 0.0, 'commit_mb': 50.0, 'handles': 700}]
        samples += [{'cycle': cycle, 'elapsed_s': cycle * 20.0, 'commit_mb': 50.0 + cycle * 0.1, 'handles': 700}
                    for cycle in range(100, 401, 2)]
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / 'soak.json'
            path.write_text(json.dumps({'ok': True, 'cycles': 400, 'warmup_cycles': 5, 'samples': samples}),
                            encoding='utf-8')
            summary = soak_report.summarise(str(path))
        self.assertEqual(summary['mb_per_cycle_100_300'], 0.1)
        self.assertEqual(summary['mb_per_cycle_300_end'], 0.1)
        self.assertEqual(summary['seconds_per_cycle'], 20.0)
        self.assertEqual(summary['sample_gaps_s'], [(0, 2000)])
        self.assertIsNone(summary['mb_per_min_2_10min'])
        self.assertEqual(summary['mb_per_min_30min_end'], 0.3)

    def test_latency_histogram_is_bounded_and_keeps_early_maximum(self):
        metrics = LatencyMetrics()
        metrics.add(70000)
        for _index in range(150000):
            metrics.add(1)
        summary = metrics.summary()
        self.assertEqual(summary['heartbeat_max_ms'], 70000)
        self.assertEqual(summary['heartbeat_p95_ms'], 10)
        self.assertEqual(summary['heartbeat_p99_ms'], 10)
        self.assertLessEqual(len(metrics.buckets), 6001)

    def test_percentiles_use_entire_run(self):
        metrics = LatencyMetrics()
        for value in [0] * 90 + [250] * 8 + [1500] * 2:
            metrics.add(value)
        self.assertEqual(metrics.summary(), {
            'heartbeat_p95_ms': 250, 'heartbeat_p99_ms': 1500, 'heartbeat_max_ms': 1500})

    def test_excessive_latency_marks_report_failed(self):
        metrics = LatencyMetrics()
        metrics.add(6000)
        with tempfile.TemporaryDirectory() as directory:
            host = types.SimpleNamespace(
                _finishing=False, timer=Mock(), samples=[], sample=lambda: {},
                _ocr_worker=None, ocr_result={'ok': True},
                latencies=metrics, scenario='lifecycle', baseline={}, violations=[],
                limits=DEFAULT_LIMITS, actions=2, restored=True, phase='resource checkpoint',
                cycles=3, warmup_cycles=2, expected_path='', window=Mock(),
                measurement_started=time.monotonic(),
                report=Path(directory) / 'report.json')
            host.window.get_current_tab_widget.return_value = types.SimpleNamespace(current_path='')
            with patch('tabexplorer.runtime_validation.QTimer.singleShot'):
                RuntimeValidation.finish(host, '')
            report = json.loads(host.report.read_text(encoding='utf-8'))
            self.assertFalse(report['ok'])
            self.assertEqual(report['error'], 'Responsiveness budget exceeded')
            self.assertTrue(any('heartbeat_max_ms' in error for error in report['violations']))
            self.assertEqual(report['measured_cycles'], 1)

    def test_ocr_requires_real_chinese_and_english_output(self):
        for text, error, expected in (
                ('\u79bb\u7ebf\u6587\u5b57\u8bc6\u522b \u4e2d\u6587\u6d4b\u8bd5\nHello World 12345', '', True),
                ('Hello World 12345', '', False),
                ('', 'DLL initialization failed', False)):
            with self.subTest(text=text, error=error):
                host = types.SimpleNamespace(finish=Mock())
                RuntimeValidation.ocr_completed(host, text, error)
                self.assertEqual(host.ocr_result['ok'], expected)
                if expected:
                    host.finish.assert_not_called()
                else:
                    host.finish.assert_called_once()
                    self.assertIn('OCR validation failed', host.finish.call_args.args[0])

    def test_core_runtime_validation_skips_uninstalled_optional_ocr(self):
        from tabexplorer.runtime_validation import RuntimeValidation
        host = types.SimpleNamespace(ocr_result=None)
        with patch('tabexplorer.optional_components.component_installed', return_value=False):
            RuntimeValidation.start_ocr(host)
        self.assertEqual(host.ocr_result, {
            'ok': None, 'skipped': 'optional component not installed'})

    def test_invalid_budget_configuration_rejected_before_launch(self):
        from tools.validate_runtime import validate
        with tempfile.TemporaryDirectory() as directory:
            report = Path(directory) / 'untouched.json'
            with patch('tools.validate_runtime.subprocess.Popen') as launch:
                for limits in ({'typo': 1}, {'handles': -1}, {'handles': float('nan')}, []):
                    with self.subTest(limits=limits), self.assertRaises(ValueError):
                        validate([], report, limits=limits)
                with self.assertRaises(ValueError):
                    validate([], report, timeout=-1)
                launch.assert_not_called()
                self.assertFalse(report.exists())

    def test_validation_isolates_components_from_existing_installation(self):
        from tools.validate_runtime import validate
        with tempfile.TemporaryDirectory() as directory, \
                patch.dict(os.environ, {'TABEX_COMPONENTS_DIR': str(Path(directory) / 'personal')}), \
                patch('tools.validate_runtime.subprocess.Popen', side_effect=RuntimeError('stop')) as launch:
            with self.assertRaisesRegex(RuntimeError, 'stop'):
                validate(['program.exe'], Path(directory) / 'report.json')
            environment = launch.call_args.kwargs['env']
            self.assertNotEqual(environment['TABEX_COMPONENTS_DIR'], os.environ['TABEX_COMPONENTS_DIR'])
            self.assertEqual(Path(environment['TABEX_COMPONENTS_DIR']).name, 'components')

    def test_validation_enables_diagnostics_in_isolated_config(self):
        from tools.validate_runtime import validate

        def check_config(_command, **kwargs):
            data = Path(kwargs['env']['TABEX_DATA_DIR'])
            config = json.loads((data / 'TabEx_config' / 'config.json').read_text(encoding='utf-8'))
            self.assertTrue(config['debug_mode'])
            raise RuntimeError('stop')

        with tempfile.TemporaryDirectory() as directory, \
                patch('tools.validate_runtime.subprocess.Popen', side_effect=check_config):
            with self.assertRaisesRegex(RuntimeError, 'stop'):
                validate(['program.exe'], Path(directory) / 'report.json')
