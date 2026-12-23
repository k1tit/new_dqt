"""Проверки разбора фиксированных заголовков SAP-выгрузки."""

from __future__ import annotations

import unittest

import pandas as pd

from utils.sap_fixed_headers import AUSP_HEADER, MAKT_HEADER, MARA_HEADER, MARC_HEADER, MARM_HEADER, apply_fixed_sap_header


class FixedSapHeaderTests(unittest.TestCase):
    def test_ausp_unnamed_columns_take_the_fixed_header(self):
        frame = pd.DataFrame([['100', '15', '829']], columns=['col_0', 'col_1', 'col_2'])
        wide = pd.concat(
            [frame, pd.DataFrame([[''] * (len(AUSP_HEADER) - 3)], columns=[f'col_{i}' for i in range(3, len(AUSP_HEADER))])],
            axis=1,
        )
        bound = apply_fixed_sap_header(wide, 'AUSP')
        self.assertEqual(list(AUSP_HEADER), list(bound.columns))
        self.assertEqual('829', bound.iloc[0]['ATINN'])

    def test_ausp_header_row_is_promoted(self):
        columns = [f'col_{i}' for i in range(len(AUSP_HEADER))]
        frame = pd.DataFrame([list(AUSP_HEADER), ['100', '15', '829'] + [''] * (len(AUSP_HEADER) - 3)], columns=columns)
        bound = apply_fixed_sap_header(frame, 'AUSP 829.861')
        self.assertEqual(list(AUSP_HEADER), list(bound.columns))
        self.assertEqual(1, len(bound))
        self.assertEqual('829', bound.iloc[0]['ATINN'])

    def test_named_ausp_header_stays(self):
        frame = pd.DataFrame({'MANDT': ['100'], 'OBJEK': ['15'], 'ATINN': ['829'], 'ATWRT': ['ABC']})
        bound = apply_fixed_sap_header(frame, 'AUSP')
        self.assertEqual(['MANDT', 'OBJEK', 'ATINN', 'ATWRT'], list(bound.columns))

    def test_makt_uses_its_own_header(self):
        frame = pd.DataFrame([['100', '10', 'E', 'COKE', 'COKE']], columns=['c0', 'c1', 'c2', 'c3', 'c4'])
        bound = apply_fixed_sap_header(frame, 'MAKT')
        self.assertEqual(list(MAKT_HEADER), list(bound.columns))
        self.assertEqual('E', bound.iloc[0]['SPRAS'])

    def test_marc_unnamed_columns_take_the_fixed_header(self):
        row = ['100', '10', '3600'] + [''] * (len(MARC_HEADER) - 3)
        frame = pd.DataFrame([row], columns=[f'col_{i}' for i in range(len(MARC_HEADER))])
        bound = apply_fixed_sap_header(frame, 'MARC')
        self.assertEqual(list(MARC_HEADER), list(bound.columns))
        self.assertEqual('3600', bound.iloc[0]['WERKS'])
        self.assertEqual('DISMM', bound.columns[37])

    def test_named_marc_header_stays(self):
        frame = pd.DataFrame({'MATNR': ['10'], 'WERKS': ['3600'], 'DISMM': ['ND']})
        bound = apply_fixed_sap_header(frame, 'MARC')
        self.assertEqual(['MATNR', 'WERKS', 'DISMM'], list(bound.columns))

    def test_mara_unnamed_columns_take_the_fixed_header(self):
        row = [''] * len(MARA_HEADER)
        row[1] = '10'
        row[10] = 'ZFG'
        row[-2] = 'COLA'
        frame = pd.DataFrame([row], columns=[f'col_{i}' for i in range(len(MARA_HEADER))])
        bound = apply_fixed_sap_header(frame, 'MARA')
        self.assertEqual(list(MARA_HEADER), list(bound.columns))
        self.assertEqual('ZFG', bound.iloc[0]['MTART'])
        self.assertEqual('COLA', bound.iloc[0]['MAKTX'])

    def test_mara_partial_name_still_takes_the_fixed_header(self):
        columns = ['MANDT'] + [f'col_{i}' for i in range(1, len(MARA_HEADER))]
        row = [''] * len(MARA_HEADER)
        row[10] = 'ZFG'
        frame = pd.DataFrame([row], columns=columns)
        bound = apply_fixed_sap_header(frame, 'MARA')
        self.assertEqual(list(MARA_HEADER), list(bound.columns))
        self.assertEqual('ZFG', bound.iloc[0]['MTART'])

    def test_mara_header_row_of_different_width_is_promoted(self):
        names = ['MANDT', 'MATNR', 'MTART', 'MEINS', 'MAKTX']
        frame = pd.DataFrame([names, ['100', '10', 'ZFG', 'CS', 'COLA']], columns=[f'col_{i}' for i in range(5)])
        bound = apply_fixed_sap_header(frame, 'MARA')
        self.assertEqual(names, list(bound.columns))
        self.assertEqual(1, len(bound))
        self.assertEqual('ZFG', bound.iloc[0]['MTART'])

    def test_mara_wrong_width_without_header_row_stays(self):
        frame = pd.DataFrame([['10', 'ZFG']], columns=['col_0', 'col_1'])
        bound = apply_fixed_sap_header(frame, 'MARA')
        self.assertEqual(['col_0', 'col_1'], list(bound.columns))

    def test_mara_named_keys_without_rule_column_take_the_fixed_header(self):
        columns = list(MARA_HEADER)
        columns[columns.index('EAN11')] = 'col_ean'
        row = [''] * len(MARA_HEADER)
        row[1] = '10'
        row[10] = 'ZFG'
        row[-2] = 'COLA'
        row[columns.index('col_ean')] = '4600000000000'
        frame = pd.DataFrame([row], columns=columns)
        bound = apply_fixed_sap_header(frame, 'MARA')
        self.assertEqual(list(MARA_HEADER), list(bound.columns))
        self.assertEqual('4600000000000', bound.iloc[0]['EAN11'])

    def test_named_mara_rule_columns_stay_when_width_differs(self):
        frame = pd.DataFrame({
            'MATNR': ['10'], 'MTART': ['ZFG'], 'MAKTX': ['COLA'], 'MATKL': ['1001'],
            'MEINS': ['CS'], 'EAN11': ['460'], 'WRKST': ['BAN'], 'MTPOS_MARA': ['NORM'],
            'RMATP': ['11'], 'TEMPB': ['01'], 'MHDHB': ['10'], 'GEWEI': ['KG'],
            'BRGEW': ['1'], 'NTGEW': ['1'],
        })
        bound = apply_fixed_sap_header(frame, 'MARA')
        self.assertEqual(list(frame.columns), list(bound.columns))

    def test_mara_always_replaces_current_header_when_width_matches(self):
        columns = list(MARA_HEADER)
        columns[0] = 'Client'
        row = ['100', '10'] + [''] * (len(MARA_HEADER) - 2)
        row[10] = 'ZFG'
        row[-2] = 'COLA'
        frame = pd.DataFrame([row], columns=columns)
        bound = apply_fixed_sap_header(frame, 'MARA')
        self.assertEqual(list(MARA_HEADER), list(bound.columns))
        self.assertEqual('10', bound.iloc[0]['MATNR'])
        self.assertEqual('ZFG', bound.iloc[0]['MTART'])
        self.assertEqual('COLA', bound.iloc[0]['MAKTX'])

    def test_marm_unnamed_columns_take_the_fixed_header(self):
        row = ['100', '10', 'CS', '12', '1', '', '4600000000000'] + [''] * (len(MARM_HEADER) - 7)
        frame = pd.DataFrame([row], columns=[f'col_{i}' for i in range(len(MARM_HEADER))])
        bound = apply_fixed_sap_header(frame, 'MARM')
        self.assertEqual(list(MARM_HEADER), list(bound.columns))
        self.assertEqual('CS', bound.iloc[0]['MEINH'])
        self.assertEqual('4600000000000', bound.iloc[0]['EAN11'])

    def test_named_marm_header_stays(self):
        frame = pd.DataFrame({'MATNR': ['10'], 'MEINH': ['PAL'], 'UMREZ': ['48'], 'UMREN': ['1']})
        bound = apply_fixed_sap_header(frame, 'MARM')
        self.assertEqual(['MATNR', 'MEINH', 'UMREZ', 'UMREN'], list(bound.columns))

    def test_marm_export_aliases_become_technical_names(self):
        frame = pd.DataFrame({'Material': ['10'], 'AUn': ['CS'], 'Numerator': ['12'], 'Denom': ['1']})
        bound = apply_fixed_sap_header(frame, 'MARM')
        self.assertEqual('10', bound.iloc[0]['MATNR'])
        self.assertEqual('CS', bound.iloc[0]['MEINH'])

    def test_marm_without_mandt_unnamed_columns_bind(self):
        row = ['10', 'CS', '12', '1'] + [''] * (len(MARM_HEADER) - 5)
        frame = pd.DataFrame([row], columns=[f'col_{i}' for i in range(len(MARM_HEADER) - 1)])
        bound = apply_fixed_sap_header(frame, 'MARM')
        self.assertEqual('10', bound.iloc[0]['MATNR'])
        self.assertEqual('CS', bound.iloc[0]['MEINH'])

    def test_ausp_width_39_always_takes_technical_header(self):
        columns = [f'col_{i}' for i in range(len(AUSP_HEADER))]
        row = ['100', '15', '841'] + [''] * (len(AUSP_HEADER) - 3)
        frame = pd.DataFrame([row], columns=columns)
        bound = apply_fixed_sap_header(frame, 'AUSP')
        self.assertEqual(list(AUSP_HEADER), list(bound.columns))
        self.assertEqual('841', bound.iloc[0]['ATINN'])

    def test_ausp_width_is_not_renamed_as_makt(self):
        frame = pd.DataFrame([['x'] * len(AUSP_HEADER)], columns=[f'col_{i}' for i in range(len(AUSP_HEADER))])
        bound = apply_fixed_sap_header(frame, 'MAKT')
        self.assertEqual([f'col_{i}' for i in range(len(AUSP_HEADER))], list(bound.columns))


if __name__ == '__main__':
    unittest.main()
