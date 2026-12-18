"""Run selected TabEx tests from the project root and print only the unittest report.

    python tools/run_tests.py                       # whole suite
    python tools/run_tests.py test_updater          # one module
    python tools/run_tests.py test_regressions_ui.InterfaceTests.test_x
"""

import io
import os
from pathlib import Path
import sys
import unittest

ROOT = Path(__file__).resolve().parents[1]
TESTS = ROOT / 'tests'


def main(argv):
    os.chdir(ROOT)
    sys.path[:0] = [str(TESTS), str(ROOT)]
    loader = unittest.TestLoader()
    suite = loader.loadTestsFromNames(argv) if argv else loader.discover(str(TESTS))
    stream = io.StringIO()
    real_stdout, real_stderr = sys.stdout, sys.stderr
    sys.stdout = sys.stderr = io.StringIO()  # application debug prints
    try:
        result = unittest.TextTestRunner(stream=stream, verbosity=1).run(suite)
    finally:
        sys.stdout, sys.stderr = real_stdout, real_stderr
    print(stream.getvalue())
    return 0 if result.wasSuccessful() else 1


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
