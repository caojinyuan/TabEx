import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / 'tools'))

import check_i18n  # noqa: E402


class TranslationIntegrityTests(unittest.TestCase):
    def test_translation_dictionaries_have_no_duplicate_keys(self):
        self.assertEqual(check_i18n.duplicate_keys(), [])


if __name__ == '__main__':
    unittest.main()
