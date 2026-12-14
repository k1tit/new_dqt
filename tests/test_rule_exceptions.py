"""Проверки белого списка: город и клиент остаются в оценке и считаются успешными."""

import unittest

import pandas as pd

from utils.rule_exceptions import (
    clear_errors_for_exceptions,
    load_customer_partner_exceptions,
    load_rule_exceptions,
    partner_exception_mask,
    value_exception_mask,
)
from validators.completeness import CompletenessValidator
from validators.conformity import ConformityValidator


class RuleExceptionsTests(unittest.TestCase):
    def setUp(self):
        load_rule_exceptions.cache_clear()
        load_customer_partner_exceptions.cache_clear()

    def test_city_exception_marks_digit_city_ok(self):
        df = pd.DataFrame({
            'CITY1': ['МОСКВА', 'А/Д М-5', 'ГОРОД 12', 'Х. СУХОВ 2-Й;'],
        })
        total, errors, error_df = ConformityValidator({
            'rule_code': 'RCCONF_22.4',
            'rule_description': 'city',
            'matched_column': 'CITY1',
        }).validate(df, 'CITY1')
        self.assertEqual(4, total)
        self.assertEqual(1, errors)
        self.assertEqual(['ГОРОД 12'], list(error_df['CITY1']))

    def test_partner_exception_keeps_row_in_total_as_ok(self):
        df = pd.DataFrame({
            'KUNNR': ['3888888844', '1'],
            'KONDA': ['', ''],
        })
        total, errors, error_df = CompletenessValidator({
            'rule_code': 'RCCOMP_148.1',
            'rule_description': 'price group',
            'matched_column': 'KONDA',
        }).validate(df, 'KONDA')
        self.assertEqual(2, total)
        self.assertEqual(1, errors)
        self.assertEqual(['1'], list(error_df['KUNNR'].astype(str)))

    def test_value_and_partner_helpers(self):
        self.assertTrue(bool(value_exception_mask(pd.Series(['А/Д М-7']), 'RCCONF_22.4').iloc[0]))
        self.assertTrue(bool(partner_exception_mask(
            pd.DataFrame({'PARTNER': ['3800161717']}), 'RCCONF_50.1'
        ).iloc[0]))
        mask = pd.Series([True, True])
        cleared = clear_errors_for_exceptions(
            pd.DataFrame({'KUNNR': ['3888888844', '9']}),
            'RCCOMP_170.1',
            mask,
        )
        self.assertEqual([False, True], list(cleared))

    def test_global_customer_partner_is_ok_on_other_rc_rule(self):
        self.assertIn('3800000133', load_customer_partner_exceptions())
        df = pd.DataFrame({
            'KUNNR': ['3800000133', '999'],
            'FOO': ['', ''],
        })
        total, errors, error_df = CompletenessValidator({
            'rule_code': 'RCCOMP_999.9',
            'rule_description': 'foo',
            'matched_column': 'FOO',
        }).validate(df, 'FOO')
        self.assertEqual(2, total)
        self.assertEqual(1, errors)
        self.assertEqual(['999'], list(error_df['KUNNR'].astype(str)))

    def test_material_rule_ignores_customer_partner_list(self):
        mask = partner_exception_mask(
            pd.DataFrame({'KUNNR': ['3800000133']}),
            'RPCONF_199.10',
        )
        self.assertFalse(bool(mask.iloc[0]))


if __name__ == '__main__':
    unittest.main()
