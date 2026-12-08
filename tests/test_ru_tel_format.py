"""RCCONF_39.5 следует формуле LEN=10 и первая цифра не 8, либо LEN=11 и первая цифра 8."""

from __future__ import annotations

import unittest

import pandas as pd

from utils.ru_tel_format import invalid_rccconf_39_5_mask, is_valid_rccconf_39_5_value


class RuTelFormat395Tests(unittest.TestCase):
    def test_formula_on_digit_string(self):
        valid = [
            '9123456789',
            '7123456789',
            '0123456789',
            '81234567890',
            '80123456789',
            '89123456789',
            '+8 (012) 345-67-89',
            '7-123-456-789',
        ]
        invalid = [
            '8123456789',
            '79123456789',
            '91234567890',
            '123456789',
            '812345678901',
        ]
        for value in valid:
            self.assertTrue(is_valid_rccconf_39_5_value(value, 'RCCONF_39.5'), value)
        for value in invalid:
            self.assertFalse(is_valid_rccconf_39_5_value(value, 'RCCONF_39.5'), value)

    def test_filled_persnumber_rule_is_unchanged(self):
        self.assertTrue(is_valid_rccconf_39_5_value('9123456789', 'RCCONF_39.5.2'))
        self.assertTrue(is_valid_rccconf_39_5_value('79123456789', 'RCCONF_39.5.2'))
        self.assertFalse(is_valid_rccconf_39_5_value('7123456789', 'RCCONF_39.5.2'))

    def test_mask_matches_formula(self):
        series = pd.Series(['9123456789', '8123456789', '80123456789', '79123456789', ''])
        mask = invalid_rccconf_39_5_mask(series, 'RCCONF_39.5')
        self.assertEqual([False, True, False, True, False], mask.tolist())


if __name__ == '__main__':
    unittest.main()
