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
        for rule_code in ('RCCONF_39.5', 'RCCONF_39.5.2'):
            for value in valid:
                self.assertTrue(is_valid_rccconf_39_5_value(value, rule_code), f'{rule_code} {value}')
            for value in invalid:
                self.assertFalse(is_valid_rccconf_39_5_value(value, rule_code), f'{rule_code} {value}')

    def test_mask_matches_formula(self):
        series = pd.Series(['9123456789', '8123456789', '80123456789', '79123456789', ''])
        expected = [False, True, False, True, False]
        self.assertEqual(expected, invalid_rccconf_39_5_mask(series, 'RCCONF_39.5').tolist())
        self.assertEqual(expected, invalid_rccconf_39_5_mask(series, 'RCCONF_39.5.2').tolist())


if __name__ == '__main__':
    unittest.main()
