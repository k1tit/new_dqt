import json
import unittest
from pathlib import Path

import pandas as pd

from core.checker import FastDataQualityChecker


class AuspRedOutletTests(unittest.TestCase):
    def setUp(self):
        config_dir = Path(__file__).resolve().parents[1] / 'json files'
        rules = json.loads((config_dir / 'rules.json').read_text(encoding='utf-8'))
        mapping = json.loads((config_dir / 'conf_ausp_atinn_mapping.json').read_text(encoding='utf-8'))
        self.rules = rules['AUSP_601']
        self.checker = FastDataQualityChecker.__new__(FastDataQualityChecker)
        self.checker.load_profile = 'customer'
        self.checker.column_map = {}
        self.checker.ausp_atinn_mapping = mapping['column_name_checked_to_atinn']

    def test_both_rules_take_only_atinn_601_from_raw_and_prepared_ausp(self):
        self.assertEqual({'RCCONF_282.1', 'RCCOMP_282.1'}, {rule['rule_code'] for rule in self.rules})
        for rule in self.rules:
            for table, field in (('AUSP', 'ATWRT'), ('AUSP_601', 'RED_OUTLET')):
                with self.subTest(rule=rule['rule_code'], table=table):
                    source = pd.DataFrame({
                        'ATINN': ['0000000601', '604', 601.0, '143'],
                        field: ['X', 'N', None, 'X'],
                    })
                    filtered, column, alias = self.checker._apply_ausp_filter(
                        source, rule['column_name_checked'], table, rule=rule,
                    )
                    self.assertEqual(field, column)
                    self.assertEqual('RED_OUTLET', alias)
                    self.assertEqual([0, 2], filtered.index.tolist())
                    self.assertEqual('X', filtered[column].iloc[0])
                    self.assertTrue(pd.isna(filtered[column].iloc[1]))

    def test_prepared_slice_with_only_atinn_604_has_no_red_outlet_rows(self):
        source = pd.DataFrame({'ATINN': ['604'], 'RED_OUTLET': ['X']})
        filtered, _, _ = self.checker._apply_ausp_filter(
            source, 'RED_OUTLET', 'AUSP_601', rule=self.rules[0],
        )
        self.assertTrue(filtered.empty)
