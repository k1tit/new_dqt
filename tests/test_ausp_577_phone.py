import unittest

import pandas as pd

from core.checker import FastDataQualityChecker


class _Memory:
    def __init__(self, tables):
        self.tables = {str(name).upper(): frame for name, frame in tables.items()}

    def ensure_table_loaded(self, name, reload_if_empty=False):
        return str(name).upper() in self.tables

    def get_table(self, name):
        return self.tables.get(str(name).upper())

    def _normalize_atinn_value(self, value):
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return ''
        text = str(value).strip()
        if text.endswith('.0') and text[:-2].isdigit():
            text = text[:-2]
        return text


class Ausp577PhoneTests(unittest.TestCase):
    def _checker(self, tables):
        checker = FastDataQualityChecker.__new__(FastDataQualityChecker)
        checker.memory_manager = _Memory(tables)
        checker.column_map = {}
        checker.db_path = None
        checker._but020_mapped_df = None
        checker._but020_partner_lookup_cache = {}
        return checker

    def test_seasonal_3_from_ausp577_drops_phone_error(self):
        checker = self._checker({
            'AUSP577': pd.DataFrame({
                'GUID': ['ABC-1', 'ABC-2', 'ABC-3'],
                'ATWRT': ['3', '1', 'local segmentation'],
            }),
            'AUSP_604': pd.DataFrame({
                'GUID': ['SHOULD-NOT'],
                'ATWRT': ['3'],
            }),
            'BUT020': pd.DataFrame({
                'GUID': ['ABC1', 'ABC2', 'ABC3', 'SHOULDNOT'],
                'ADDRNUMBER': ['0000000101', '0000000102', '0000000103', '0000000199'],
            }),
        })
        errors = pd.DataFrame({
            'ADRNR': ['101', '102', '103', '199'],
            'TEL_NUMBER': ['', '123', '', ''],
        })
        kept, count = checker._forgive_adr2_local_segment_phone(
            'RCCOMP_375.1', 'ADR2', errors, len(errors),
        )
        self.assertEqual(count, 3)
        self.assertEqual(kept['ADRNR'].tolist(), ['102', '103', '199'])

    def test_dedicated_table_without_atinn_still_filters_value_3(self):
        checker = self._checker({
            'AUSP_577': pd.DataFrame({
                'OBJEK': ['G1'],
                'ATWTB': ['Seasonal'],
            }),
            'BUT020': pd.DataFrame({
                'GUID': ['G1'],
                'ADRNR': ['55'],
            }),
        })
        errors = pd.DataFrame({'ADRNR': ['55'], 'TEL_NUMBER': ['']})
        kept, count = checker._forgive_adr2_local_segment_phone(
            'RCCOMP_375.1', 'ADR2', errors, 1,
        )
        self.assertEqual(count, 0)
        self.assertTrue(kept.empty)

    def test_format_rules_keep_seasonal_phone_errors(self):
        checker = self._checker({
            'AUSP577': pd.DataFrame({'GUID': ['G1'], 'ATWRT': ['3']}),
            'BUT020': pd.DataFrame({'GUID': ['G1'], 'ADRNR': ['55']}),
        })
        errors = pd.DataFrame({'ADRNR': ['55'], 'TEL_NUMBER': ['12-34']})
        for rule_code in ('RCCONF_39.3', 'RCCONF_39.5'):
            kept, count = checker._forgive_adr2_local_segment_phone(
                rule_code, 'ADR2', errors, 1,
            )
            self.assertEqual(count, 1, rule_code)
            self.assertEqual(len(kept), 1, rule_code)

    def test_other_rule_is_not_forgiven(self):
        checker = self._checker({
            'AUSP577': pd.DataFrame({'GUID': ['G1'], 'ATWRT': ['3']}),
            'BUT020': pd.DataFrame({'GUID': ['G1'], 'ADRNR': ['55']}),
        })
        errors = pd.DataFrame({'ADRNR': ['55'], 'TEL_NUMBER': ['']})
        kept, count = checker._forgive_adr2_local_segment_phone(
            'RCCONF_39.3.2', 'ADR2', errors, 1,
        )
        self.assertEqual(count, 1)
        self.assertEqual(len(kept), 1)


if __name__ == '__main__':
    unittest.main()
