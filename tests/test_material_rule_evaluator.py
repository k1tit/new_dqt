"""Проверки материальных правил: MVKE, MARC, описание RU, область MATNR."""

from __future__ import annotations

import unittest

import pandas as pd

from utils.material_rule_evaluator import (
    _matnr,
    attach_material_description_to_errors,
    format_small_scope_comment,
    material_description_lookup,
    evaluate_ausp_bpp_rule,
    evaluate_makt_rule,
    evaluate_mara_rule,
    evaluate_rpcomp_148_1,
    evaluate_rpcomp_149_1,
    evaluate_rpcomp_30_1,
    evaluate_rpcomp_284_1,
    evaluate_rpcomp_288_1,
    evaluate_rpcomp_153_1,
    evaluate_rpcomp_199_1,
    evaluate_rpcomp_252_1,
    evaluate_rpcomp_262_1,
    evaluate_rpcomp_263_1,
    evaluate_material_rule,
    evaluate_rpconf_199_6,
    evaluate_rpconf_160_4,
    evaluate_rpconf_284_1,
    evaluate_rpconf_284_2,
    filter_frame_to_marc_matnrs,
    marc_matnr_key_set,
)


class MaterialNumberTests(unittest.TestCase):
    def test_matnr_drops_leading_zeros_with_or_without_inner_space(self):
        raw = pd.Series(['000000000 10073800', '00000000012049459', '15007740', '000000000010073800'])
        self.assertEqual(['10073800', '12049459', '15007740', '10073800'], list(_matnr(raw)))


class MaterialRuleEvaluatorTests(unittest.TestCase):
    def setUp(self):
        self.makt = pd.DataFrame({
            'MATNR': [str(i) for i in range(1, 20)],
            'SPRAS': ['E'] * 19,
            'MAKTX': [f'MATERIAL {i} RU' for i in range(1, 19)] + ['ABP MATERIAL'],
        })

    def _assert_result(self, result, total, failed):
        self.assertIsNone(result['skip_reason'])
        self.assertEqual(total, len(result['df']))
        self.assertEqual(failed, int((~result['ok_mask']).sum()))

    def test_mara_keeps_descriptions_without_standalone_ru(self):
        mara = pd.DataFrame({
            'MATNR': ['1', '2', '3', '4', '5', '6'],
            'MTART': ['ZFG', 'ZFG', 'ZFG', 'ZFG', 'ZFG', 'ZFG'],
            'MATKL': ['100', '100', '100', '100', '100', '100'],
            'GEWEI': ['KG', 'KG', 'KG', 'KG', 'KG', 'KG'],
        })
        makt = pd.DataFrame({
            'MATNR': ['1', '2', '3', '4', '5', '6'],
            'SPRAS': ['E', 'E', 'E', 'E', 'E', 'E'],
            'MAKTX': ['COLA RU', 'RUSSIA', 'CRUSH', 'ru', 'PRODUCT-RU 1L', 'TRU COKE'],
        })
        result = evaluate_mara_rule(mara, 'RPCOMP_371.1', 'GEWEI', makt)
        self._assert_result(result, 6, 0)
        self.assertEqual(['1', '2', '3', '4', '5', '6'], list(result['df']['MATNR']))

    def test_rpc166_1(self):
        mara = pd.DataFrame({
            'MATNR': ['1', '2', '3', '4', '19'],
            'MTART': ['ZFG', 'ZFGS', 'ZFG', 'ZFG', 'ZFG'],
            'MTPOS_MARA': ['NORM', 'NORM', 'ZFGD', 'ZCVI', 'NORM'],
            'MEINS': ['CS', 'EA', 'EA', 'EA', 'EA'],
        })
        result = evaluate_mara_rule(mara, 'RPCONF_166.1', 'MEINS', self.makt)
        self._assert_result(result, 4, 3)

    def test_rpc196_rules(self):
        mara = pd.DataFrame({
            'MATNR': ['1', '2', '3', '4', '5', '6'],
            'MTART': ['ZNVL', 'ZNVL', 'ZKIT', 'ZKIT', 'ZSV', 'ZSTL'],
            'MTPOS_MARA': ['ZWST', 'BAD', 'NORM', 'ZWST', 'LEIS', 'BAD'],
        })
        r10 = evaluate_mara_rule(mara, 'RPCONF_196.10', 'MTPOS_MARA', self.makt)
        r11 = evaluate_mara_rule(mara, 'RPCONF_196.11', 'MTPOS_MARA', self.makt)
        r12 = evaluate_mara_rule(mara, 'RPCONF_196.12', 'MTPOS_MARA', self.makt)
        self._assert_result(r10, 4, 2)
        self._assert_result(r11, 1, 0)
        self._assert_result(r12, 1, 1)

    def test_rpcomp_mara_completeness(self):
        mara = pd.DataFrame({
            'MATNR': ['1', '2', '3', '4'],
            'MTART': ['ZFG', 'ZFG', 'ZSTL', 'ZSF'],
            'MEINS': ['CS', 'PC', 'ST', 'KG'],
            'EAN11': ['123', '', '123', ''],
            'MTPOS_MARA': ['NORM', '', 'NORM', 'NORM'],
            'MATKL': ['1001009', '', '', '1003012'],
            'RMATP': ['9', '', '', ''],
            'TEMPB': ['01', '', '', ''],
            'MHDHB': ['10', '0', '5', '5'],
            'GEWEI': ['KG', '', 'KG', ''],
            'BRGEW': ['1', '0', '1', '2'],
            'NTGEW': ['1', '0', '1', '2'],
        })
        ean = evaluate_mara_rule(mara, 'RPCOMP_15.1', 'EAN11', self.makt)
        meins = evaluate_mara_rule(mara, 'RPCOMP_166.1', 'MEINS', self.makt)
        group = evaluate_mara_rule(mara, 'RPCOMP_253.1', 'MATKL', self.makt)
        shelf = evaluate_mara_rule(mara, 'RPCOMP_325.1', 'MHDHB', self.makt)
        weight = evaluate_mara_rule(mara, 'RPCOMP_6.1', 'BRGEW', self.makt)
        self._assert_result(ean, 2, 1)
        self._assert_result(meins, 4, 0)
        self._assert_result(group, 3, 1)
        self._assert_result(shelf, 2, 1)
        self._assert_result(weight, 1, 0)

    def test_rpconf_15_1_reads_marm_ean_and_factor(self):
        mara = pd.DataFrame({
            'MATNR': ['1', '2'],
            'MTART': ['ZFG', 'ZFG'],
            'EAN11': ['111', '222'],
        })
        marm = pd.DataFrame({
            'MATNR': ['1', '1', '2'],
            'MEINH': ['CS', 'PAL', 'CS'],
            'UMREZ': ['12', '48', '12'],
            'UMREN': ['1', '1', '1'],
            'EAN11': ['111', '111', '222'],
        })
        loader = lambda name: marm if str(name).upper() == 'MARM' else pd.DataFrame()
        result = evaluate_mara_rule(mara, 'RPCONF_15.1', 'EAN11', self.makt, loader)
        self._assert_result(result, 2, 1)

    def test_rpconf_15_1_says_marm_columns_missing(self):
        mara = pd.DataFrame({'MATNR': ['1'], 'MTART': ['ZFG'], 'EAN11': ['111']})
        marm = pd.DataFrame({'col_0': ['1'], 'col_1': ['CS']})
        loader = lambda name: marm if str(name).upper() == 'MARM' else pd.DataFrame()
        result = evaluate_mara_rule(mara, 'RPCONF_15.1', 'EAN11', self.makt, loader)
        self.assertTrue(str(result['skip_reason']).startswith('RPCONF_15.1: в MARM нет колонок MATNR или MEINH'))

    def test_rpconf_15_1_reads_marm_aun_alias(self):
        mara = pd.DataFrame({
            'MATNR': ['1', '2'],
            'MTART': ['ZFG', 'ZFG'],
            'EAN11': ['111', '222'],
        })
        marm = pd.DataFrame({
            'Material': ['1', '1', '2'],
            'AUn': ['CS', 'PAL', 'CS'],
            'Numerator': ['12', '48', '12'],
            'Denom': ['1', '1', '1'],
            'EAN/UPC': ['111', '111', '222'],
        })
        loader = lambda name: marm if str(name).upper() == 'MARM' else pd.DataFrame()
        result = evaluate_mara_rule(mara, 'RPCONF_15.1', 'EAN11', self.makt, loader)
        self._assert_result(result, 2, 1)

    def test_rpc253_16_uses_group_description_reference(self):
        mara = pd.DataFrame({
            'MATNR': ['1', '2', '3', '4'],
            'MTART': ['ZRW', 'ZRW', 'ZRW', 'ZRW'],
            'MATKL': ['1001001', '1001001', '1001002', '1001999'],
        })
        makt = pd.DataFrame({
            'MATNR': ['1', '2', '3', '4'],
            'SPRAS': ['E', 'E', 'E', 'E'],
            'MAKTX': ['GAS CO2', 'WATER', 'FLAV ORANGE', 'GAS CO2'],
        })
        result = evaluate_mara_rule(mara, 'RPCONF_253.16', 'MATKL', makt)
        self._assert_result(result, 3, 1)
        self.assertEqual(['1', '2', '3'], list(result['df']['MATNR']))

    def test_rpc77_1_reads_spr_mm_weight_from_ausp(self):
        mara = pd.DataFrame({
            'MATNR': ['10', '11'],
            'MTART': ['ZSF', 'ZRW'],
            'NTGEW': [1.5, 2.0],
            'GEWEI': ['KG', 'KG'],
        })
        tables = {
            'AUSP': pd.DataFrame({
                'OBJEK': ['10', '11'],
                'ATINN': ['841', '841'],
                'ATFLV': [1500, 1000],
                'ATWRT': ['', ''],
                'KLART': ['001', '001'],
            }),
        }
        result = evaluate_mara_rule(
            mara,
            'RPCONF_77.1',
            'NTGEW',
            self.makt,
            loader=lambda name: tables.get(name, pd.DataFrame()),
        )
        self._assert_result(result, 2, 1)
        self.assertEqual(['10', '11'], list(result['df']['MATNR']))
        self.assertEqual([True, False], list(result['ok_mask']))

    def test_rpc371_5_uses_weight_reference_v2(self):
        mara = pd.DataFrame({
            'MATNR': ['1', '2', '3', '4', '5'],
            'MTART': ['ZRW', 'ZRW', 'ZRW', 'ZRW', 'ZRW'],
            'MATKL': ['1001003', '1001003', '1004009', '1004009', '1004009'],
            'MEINS': ['KG', 'KG', 'EA', 'EA', 'EA'],
            'GEWEI': ['KG', 'KG', 'G', 'G', 'G'],
            'NTGEW': ['1', '2', '20', '20', '20'],
        })
        makt = pd.DataFrame({
            'MATNR': ['1', '2', '3', '4', '5'],
            'SPRAS': ['E', 'E', 'E', 'E', 'E'],
            'MAKTX': ['CO2 BULK', 'CO2 BULK', 'TRAY SMALL', 'HANDLE PACK', 'PLAIN PADLESS'],
        })
        result = evaluate_mara_rule(mara, 'RPCONF_371.5', 'NTGEW', makt)
        self._assert_result(result, 5, 2)
        self.assertEqual([True, False, True, False, True], list(result['ok_mask']))

    def test_makt_text_rules(self):
        makt = pd.DataFrame({
            'SPRAS': ['E', 'E', 'E', 'R'],
            'MAKTX': ['UPPER CASE', 'Mixed Case', 'DOUBLE  SPACE', 'Mixed Russian'],
        })
        upper = evaluate_makt_rule(makt, 'RPCONF_225.4', 'MAKTX')
        spaces = evaluate_makt_rule(makt, 'RPCONF_225.5', 'MAKTX')
        self._assert_result(upper, 4, 2)
        self._assert_result(spaces, 4, 1)

    def test_makt_text_rules_without_spras(self):
        makt = pd.DataFrame({'MAKTX': ['UPPER CASE', 'Mixed Case', 'DOUBLE  SPACE']})
        upper = evaluate_makt_rule(makt, 'RPCONF_225.4', 'MAKTX')
        spaces = evaluate_makt_rule(makt, 'RPCONF_225.5', 'MAKTX')
        self.assertIsNone(upper['skip_reason'])
        self.assertIsNone(spaces['skip_reason'])
        self._assert_result(upper, 3, 1)
        self._assert_result(spaces, 3, 1)

    def test_rpc53_1(self):
        ausp = pd.DataFrame({
            'ATINN': ['829', '829', '829'],
            'OBJEK': ['000000000000000010', '000000000000000011', '000000000000000012'],
            'ATWRT': ['BPP_OK', 'BPP_BAD', 'ZZZZZZZZZZ'],
            'KLART': ['001', '001', '001'],
            'SAP_CLUSTER': ['CL1', 'CL1', 'CL1'],
            'ATZHL': ['1', '1', '1'],
        })
        tables = {
            'MARA': pd.DataFrame({
                'MATNR': ['10', '11', '12'],
                'MTART': ['ZFG', 'ZFGS', 'ZFGC'],
                'SAP_CLUSTER': ['CL1', 'CL1', 'CL1'],
            }),
            'CAWN_M': pd.DataFrame({'ATWRT': ['BPP_OK']}),
            'CAWNT_M': pd.DataFrame({'ATWRT': ['BPP_OK'], 'ATWTB': ['VALID']}),
            'ZMDM_BPP_CODET': pd.DataFrame({'ATWRT': ['BPP_BAD'], 'ATWTB': ['SHOULD NOT COUNT']}),
        }
        result = evaluate_ausp_bpp_rule(
            ausp,
            'RPCONF_53.1',
            'ATWRT',
            lambda name: tables.get(name, pd.DataFrame()),
        )
        self._assert_result(result, 2, 1)
        self.assertEqual('CAWN_M+CAWNT_M', result['stats']['reference'])

    def test_rpcomp_53_1_flags_missing_and_placeholder_bpp(self):
        ausp = pd.DataFrame({
            'ATINN': ['829', '829'],
            'OBJEK': ['000000000000000010', '000000000000000011'],
            'ATWRT': ['BPP_OK', 'ZZZZZZZZZZ'],
            'KLART': ['001', '001'],
            'ATZHL': ['1', '1'],
        })
        tables = {
            'MARA': pd.DataFrame({
                'MATNR': ['10', '11', '12', '13'],
                'MTART': ['ZFG', 'ZFGS', 'ZFG', 'ZRW'],
            }),
        }
        result = evaluate_ausp_bpp_rule(
            ausp,
            'RPCOMP_53.1',
            'ATWRT',
            lambda name: tables.get(name, pd.DataFrame()),
        )
        self._assert_result(result, 3, 2)
        self.assertEqual(['10', '11', '12'], list(result['df']['MATNR']))
        self.assertEqual([True, False, False], list(result['ok_mask']))

    def test_rpc53_2_compares_mvgr_with_bpp_attributes(self):
        ausp = pd.DataFrame({
            'ATINN': ['829', '829', '829'],
            'OBJEK': ['10', '11', '12'],
            'ATWRT': ['ABCDWXYZ', 'ABCDWXYZ', 'ABCDWXYZ'],
            'KLART': ['001', '001', '001'],
            'ATZHL': ['1', '1', '1'],
        })
        tables = {
            'MARA': pd.DataFrame({
                'MATNR': ['10', '11', '12'],
                'MTART': ['ZFG', 'ZFG', 'ZFG'],
                'MTPOS_MARA': ['NORM', 'ZCVP', 'NORM'],
            }),
            'MVKE': pd.DataFrame({
                'MATNR': ['10', '11', '12'],
                'MVGR1': ['BR', 'BR', 'OTHER'],
                'MVGR2': ['FL', 'FL', 'FL'],
                'MVGR3': ['PET', 'PET', 'PET'],
                'MVGR4': ['050', '050', '050'],
                'MVGR5': ['CS', 'CS', 'CS'],
            }),
            'ZMDM_BP_CODE': pd.DataFrame({'ATWRT4': ['ABCD'], 'MVGR1': ['BR'], 'MVGR2': ['FL']}),
            'ZMDM_PACK_CODE': pd.DataFrame({
                'PACKAGE_CODE': ['WXYZ'],
                'pack_type': ['PET'],
                'pack_size': ['050'],
                'sales_unit': ['CS'],
            }),
        }
        result = evaluate_ausp_bpp_rule(
            ausp,
            'RPCONF_53.2',
            'ATWRT',
            lambda name: tables.get(name, pd.DataFrame()),
        )
        self._assert_result(result, 2, 1)
        self.assertEqual(['10', '12'], list(result['df']['MATNR']))

    def test_rpc53_2_reads_zmdm_tables_under_alias_names(self):
        ausp = pd.DataFrame({
            'ATINN': ['829'],
            'OBJEK': ['10'],
            'ATWRT': ['ABCDWXYZ'],
            'KLART': ['001'],
            'ATZHL': ['1'],
        })
        tables = {
            'MARA': pd.DataFrame({
                'MATNR': ['10'],
                'MTART': ['ZFG'],
                'MTPOS_MARA': ['NORM'],
            }),
            'MVKE': pd.DataFrame({
                'MATNR': ['10'],
                'MVGR1': ['BR'],
                'MVGR2': ['FL'],
                'MVGR3': ['PET'],
                'MVGR4': ['050'],
                'MVGR5': ['CS'],
            }),
            'ZMDM BP CODE': pd.DataFrame({'ATWRT4': ['ABCD'], 'MVGR1': ['BR'], 'MVGR2': ['FL']}),
            'ZMDM PACK CODE': pd.DataFrame({
                'PACKAGE_CODE': ['WXYZ'],
                'pack_type': ['PET'],
                'pack_size': ['050'],
                'sales_unit': ['CS'],
            }),
        }
        result = evaluate_ausp_bpp_rule(
            ausp,
            'RPCONF_53.2',
            'ATWRT',
            lambda name: tables.get(name, pd.DataFrame()),
        )
        self._assert_result(result, 1, 0)

    def test_rpc53_1_picks_bpp_atinn_from_mixed_ausp(self):
        ausp = pd.DataFrame({
            'ATINN': ['24', '143', '0000000829', '868', '829'],
            'OBJEK': ['1', '2', '000000000000000010', '000000000000000011', '000000000000000013'],
            'ATWRT': ['COOLER', 'CAF', 'BPP_OK', 'BPP_BAD', 'IGNORE_KLART'],
            'KLART': ['002', '001', '001', '001', '002'],
            'ATZHL': ['1', '1', '1', '1', '1'],
        })
        tables = {
            'MARA': pd.DataFrame({
                'MATNR': ['10', '11', '13'],
                'MTART': ['ZFG', 'ZFGS', 'ZFG'],
            }),
            'CAWN_M': pd.DataFrame({'ATWRT': ['BPP_OK']}),
            'ZMDM_BPP_CODET': pd.DataFrame({'ATWRT': ['BPP_BAD'], 'ATWTB': ['SHOULD NOT COUNT']}),
        }
        result = evaluate_ausp_bpp_rule(
            ausp,
            'RPCONF_53.1',
            'ATWRT',
            lambda name: tables.get(name, pd.DataFrame()),
        )
        self._assert_result(result, 2, 1)
        self.assertEqual(2, result['stats']['bpp_rows'])
        self.assertEqual({'BPP_OK', 'BPP_BAD'}, set(result['df']['ATWRT']))

    def test_rpc53_1_uses_cabn_atinn(self):
        ausp = pd.DataFrame({
            'ATINN': ['24', '1001', '829'],
            'OBJEK': ['1', '000000000000000010', '000000000000000099'],
            'ATWRT': ['COOLER', 'BPP_OK', 'BPP_BAD'],
            'KLART': ['002', '001', '001'],
            'ATZHL': ['1', '1', '1'],
        })
        tables = {
            'CABN': pd.DataFrame({'ATINN': ['1001'], 'ATNAM': ['CCHBC_BPP_CODE']}),
            'MARA': pd.DataFrame({'MATNR': ['10', '99'], 'MTART': ['ZFG', 'ZFG']}),
            'CAWN_M': pd.DataFrame({'ATWRT': ['BPP_OK']}),
        }
        result = evaluate_ausp_bpp_rule(
            ausp,
            'RPCONF_53.1',
            'ATWRT',
            lambda name: tables.get(name, pd.DataFrame()),
        )
        self._assert_result(result, 1, 0)
        self.assertEqual('CABN.ATNAM=CCHBC_BPP_CODE', result['stats']['bpp_atinn_source'])
        self.assertEqual(['BPP_OK'], list(result['df']['ATWRT']))

    def test_rpc53_1_skips_equipment_only_ausp(self):
        ausp = pd.DataFrame({
            'ATINN': ['24', '27', '30', '52'],
            'OBJEK': ['1', '2', '3', '4'],
            'ATWRT': ['COOLER', 'X', 'Y', '1'],
            'KLART': ['002', '002', '002', '002'],
            'ATZHL': ['1', '1', '1', '1'],
        })
        tables = {
            'MARA': pd.DataFrame({'MATNR': ['1'], 'MTART': ['ZFG']}),
            'ZMDM_BPP_CODET': pd.DataFrame({'ATWRT': ['BPP_OK']}),
            'ZMDM_BPP_CODE': pd.DataFrame(),
        }
        result = evaluate_ausp_bpp_rule(
            ausp,
            'RPCONF_53.1',
            'ATWRT',
            lambda name: tables.get(name, pd.DataFrame()),
        )
        self.assertIsNotNone(result['skip_reason'])
        self.assertIn('24', result['skip_reason'])
        self.assertIn('equipment', result['skip_reason'].lower())

    def test_rpc53_1_does_not_read_equipment_or_customer_ausp(self):
        customer = pd.DataFrame({
            'ATINN': ['143', '868'],
            'OBJEK': ['1', '000000000000000011'],
            'ATWRT': ['CAF', 'BPP_BAD'],
            'KLART': ['001', '001'],
            'ATZHL': ['1', '1'],
        })
        equipment = pd.DataFrame({
            'ATINN': ['24', '829'],
            'OBJEK': ['1', '000000000000000099'],
            'ATWRT': ['COOLER', 'FROM_EQUIPMENT'],
            'KLART': ['002', '001'],
            'ATZHL': ['1', '1'],
        })
        pinned = pd.DataFrame({
            'ATINN': ['829'],
            'OBJEK': ['000000000000000010'],
            'ATWRT': ['BPP_OK'],
            'KLART': ['001'],
            'ATZHL': ['1'],
        })
        tables = {
            'AUSP': customer,
            'AUSP_EQUIPMENT': equipment,
            'AUSP 829.861': pinned,
            'CABN': pd.DataFrame({'ATINN': ['829'], 'ATNAM': ['CCHBC_BPP_CODE']}),
            'MARA': pd.DataFrame({'MATNR': ['10'], 'MTART': ['ZFG']}),
            'CAWN_M': pd.DataFrame({'ATWRT': ['BPP_OK']}),
            'ZMDM_BPP_CODET': pd.DataFrame({'ATWRT': ['FROM_EQUIPMENT'], 'ATWTB': ['NO']}),
        }
        result = evaluate_ausp_bpp_rule(
            equipment,
            'RPCONF_53.1',
            'ATWRT',
            lambda name: tables.get(name, pd.DataFrame()),
            table_name='AUSP_EQUIPMENT',
        )
        self._assert_result(result, 1, 0)
        self.assertEqual('AUSP 829.861', result['stats']['ausp_table'])
        self.assertEqual(['BPP_OK'], list(result['df']['ATWRT']))

    def test_rpc53_1_ignores_zmdm_and_plain_cawn(self):
        ausp = pd.DataFrame({
            'ATINN': ['829', '829'],
            'OBJEK': ['000000000000000010', '000000000000000011'],
            'ATWRT': ['BPP_OK', 'BPP_BAD'],
            'KLART': ['001', '001'],
            'ATZHL': ['1', '1'],
        })
        tables = {
            'MARA': pd.DataFrame({'MATNR': ['10', '11'], 'MTART': ['ZFG', 'ZFG']}),
            'ZMDM_BPP_CODE': pd.DataFrame({'ATWRT': ['BPP_OK']}),
            'ZMDM_BPP_CODET': pd.DataFrame({'ATWRT': ['BPP_OK'], 'ATWTB': ['VALID']}),
            'CAWN': pd.DataFrame({'ATWRT': ['BPP_OK']}),
            'CAWNT': pd.DataFrame({'ATWRT': ['BPP_OK']}),
        }
        result = evaluate_ausp_bpp_rule(
            ausp,
            'RPCONF_53.1',
            'ATWRT',
            lambda name: tables.get(name, pd.DataFrame()),
        )
        self.assertIn('CAWN_M/CAWNT_M', result['skip_reason'])

    def test_rpc53_1_uses_cawn_when_zmdm_missing(self):
        ausp = pd.DataFrame({
            'ATINN': ['829', '829'],
            'OBJEK': ['000000000000000010', '000000000000000011'],
            'ATWRT': ['BPP_OK', 'BPP_BAD'],
            'KLART': ['001', '001'],
            'ATZHL': ['1', '1'],
        })
        tables = {
            'MARA': pd.DataFrame({'MATNR': ['10', '11'], 'MTART': ['ZFG', 'ZFG']}),
            'CAWN_M': pd.DataFrame({
                'ATINN': ['829', '829', '24'],
                'ATWRT': ['BPP_OK', 'OTHER', 'COOLER'],
            }),
            'ZMDM_BPP_CODET': pd.DataFrame({'ATWRT': ['BPP_BAD'], 'ATWTB': ['NO']}),
        }
        result = evaluate_ausp_bpp_rule(
            ausp,
            'RPCONF_53.1',
            'ATWRT',
            lambda name: tables.get(name, pd.DataFrame()),
        )
        self._assert_result(result, 2, 1)
        self.assertEqual('CAWN_M', result['stats']['reference'])

    def test_rpc53_1_uses_cawn_atwrt_when_atinn_is_not_829(self):
        ausp = pd.DataFrame({
            'ATINN': ['829'],
            'OBJEK': ['000000000000000010'],
            'ATWRT': ['BPP_OK'],
            'KLART': ['001'],
            'ATZHL': ['1'],
        })
        tables = {
            'MARA': pd.DataFrame({'MATNR': ['10'], 'MTART': ['ZFG']}),
            'CAWN_M': pd.DataFrame({'ATINN': ['7'], 'ATWRT': ['BPP_OK']}),
            'CAWNT_M': pd.DataFrame({'ATINN': ['7'], 'ATWRT': ['BPP_OK'], 'ATWTB': ['NAME']}),
        }
        result = evaluate_ausp_bpp_rule(
            ausp,
            'RPCONF_53.1',
            'ATWRT',
            lambda name: tables.get(name, pd.DataFrame()),
        )
        self._assert_result(result, 1, 0)
        self.assertEqual('CAWN_M+CAWNT_M', result['stats']['reference'])

    def test_rpc53_1_uses_cawn_m_and_cawnt_m(self):
        ausp = pd.DataFrame({
            'ATINN': ['829', '829'],
            'OBJEK': ['000000000000000010', '000000000000000011'],
            'ATWRT': ['BPP_OK', 'BPP_BAD'],
            'KLART': ['001', '001'],
            'ATZHL': ['1', '1'],
        })
        tables = {
            'MARA': pd.DataFrame({'MATNR': ['10', '11'], 'MTART': ['ZFG', 'ZFG']}),
            'CAWN_M': pd.DataFrame({
                'ATINN': ['829', '829', '24'],
                'ATZHL': ['1', '2', '1'],
                'ATWRT': ['BPP_OK', 'BPP_OTHER', 'COOLER'],
            }),
            'CAWNT_M': pd.DataFrame({
                'ATINN': ['829', '829', '24'],
                'ATZHL': ['1', '2', '1'],
                'SPRAS': ['E', 'E', 'E'],
                'ATWTB': ['OK NAME', 'OTHER NAME', 'COOLER NAME'],
            }),
            'ZMDM_BPP_CODET': pd.DataFrame({
                'ATWRT': ['BPP_OK', 'BPP_BAD'],
                'ATWTB': ['OK NAME', None],
            }),
        }
        result = evaluate_ausp_bpp_rule(
            ausp,
            'RPCONF_53.1',
            'ATWRT',
            lambda name: tables.get(name, pd.DataFrame()),
        )
        self._assert_result(result, 2, 1)
        self.assertEqual('CAWN_M', result['stats']['reference'])
        self.assertEqual({'BPP_OK'}, set(result['df'].loc[result['ok_mask'], 'ATWRT']))

    def test_rpc53_1_uses_zmdm_when_cawn_slice_does_not_contain_the_code(self):
        ausp = pd.DataFrame({
            'ATINN': ['829'],
            'OBJEK': ['000000000000000010'],
            'ATWRT': ['00123'],
            'KLART': ['001'],
            'ATZHL': ['1'],
        })
        tables = {
            'MARA': pd.DataFrame({'MATNR': ['10'], 'MTART': ['ZFG']}),
            'CAWN_M': pd.DataFrame({
                'ATINN': ['829'],
                'ATZHL': ['9'],
                'ATWRT': ['OTHER'],
            }),
            'CAWNT_M': pd.DataFrame({
                'ATINN': ['829'],
                'ATZHL': ['9'],
                'SPRAS': ['E'],
                'ATWTB': ['OTHER NAME'],
            }),
            'ZMDM_BPP_CODET': pd.DataFrame({'ATWRT': ['123'], 'ATWTB': ['REAL NAME']}),
        }
        result = evaluate_ausp_bpp_rule(
            ausp,
            'RPCONF_53.1',
            'ATWRT',
            lambda name: tables.get(name, pd.DataFrame()),
        )
        self._assert_result(result, 1, 1)
        self.assertEqual('CAWN_M', result['stats']['reference'])

    def test_rpc53_1_accepts_reference_name_in_any_language(self):
        ausp = pd.DataFrame({
            'ATINN': ['829'],
            'OBJEK': ['000000000000000010'],
            'ATWRT': ['BPP_OK'],
            'KLART': ['001'],
            'ATZHL': ['1'],
        })
        tables = {
            'MARA': pd.DataFrame({'MATNR': ['10'], 'MTART': ['ZFG']}),
            'CAWN_M': pd.DataFrame({'ATINN': ['829'], 'ATZHL': ['1'], 'ATWRT': ['BPP_OK']}),
            'CAWNT_M': pd.DataFrame({
                'ATINN': ['829'],
                'ATZHL': ['1'],
                'SPRAS': ['R'],
                'ATWTB': ['ИМЯ'],
            }),
        }
        result = evaluate_ausp_bpp_rule(
            ausp,
            'RPCONF_53.1',
            'ATWRT',
            lambda name: tables.get(name, pd.DataFrame()),
        )
        self._assert_result(result, 1, 0)

    def test_rpc53_1_ignores_plain_ausp(self):
        customer = pd.DataFrame({
            'ATINN': ['143'],
            'OBJEK': ['1'],
            'ATWRT': ['CAF'],
            'KLART': ['001'],
        })
        material = pd.DataFrame({
            'ATINN': ['829'],
            'OBJEK': ['000000000000000010'],
            'ATWRT': ['BPP_OK'],
            'KLART': ['1'],
            'ATZHL': ['1'],
        })
        tables = {
            'AUSP': customer,
            'AUSP_EQUIPMENT': pd.DataFrame({
                'ATINN': ['24'],
                'OBJEK': ['9'],
                'ATWRT': ['COOLER'],
                'KLART': ['002'],
            }),
            'AUSP_MATERIAL': material,
            'AUSP 829.861': material,
            'MARA': pd.DataFrame({'MATNR': ['10'], 'MTART': ['ZFG']}),
            'CAWN_M': pd.DataFrame({'ATWRT': ['BPP_OK']}),
        }
        result = evaluate_ausp_bpp_rule(
            customer,
            'RPCONF_53.1',
            'ATWRT',
            lambda name: tables.get(name, pd.DataFrame()),
            table_name='AUSP',
        )
        self._assert_result(result, 1, 0)
        self.assertEqual('AUSP 829.861', result['stats']['ausp_table'])
        self.assertEqual(['BPP_OK'], list(result['df']['ATWRT']))

    def test_rpc53_1_uses_ausp_829_861(self):
        dump = pd.DataFrame({
            'ATINN': ['829'],
            'OBJEK': ['000000000000000010'],
            'ATWRT': ['BPP_OK'],
            'KLART': ['001'],
            'ATZHL': ['1'],
        })
        equipment = pd.DataFrame({
            'ATINN': ['24'],
            'OBJEK': ['9'],
            'ATWRT': ['COOLER'],
            'KLART': ['002'],
            'ATZHL': ['1'],
        })
        tables = {
            'AUSP 829.861': dump,
            'AUSP': equipment,
            'AUSP_EQUIPMENT': equipment,
            'MARA': pd.DataFrame({'MATNR': ['10'], 'MTART': ['ZFG']}),
            'CAWN_M': pd.DataFrame({'ATWRT': ['BPP_OK']}),
            'ZMDM_BPP_CODET': pd.DataFrame({'ATWRT': ['COOLER'], 'ATWTB': ['NO']}),
        }
        result = evaluate_ausp_bpp_rule(
            equipment,
            'RPCONF_53.1',
            'ATWRT',
            lambda name: tables.get(name, pd.DataFrame()),
            table_name='AUSP',
        )
        self._assert_result(result, 1, 0)
        self.assertEqual('AUSP 829.861', result['stats']['ausp_table'])
        self.assertEqual(['BPP_OK'], list(result['df']['ATWRT']))

    def test_rpc160_4_skips_empty_mtvfp(self):
        marc = pd.DataFrame({
            'MATNR': ['10', '11', '12', '13', '15', '19'],
            'MTVFP': ['02', None, 'KP', 'Z2', 'KP', 'KP'],
            'WERKS': ['3600', '3800', '3900', '3610', '1000', '4100'],
        })
        tables = {
            'MARA': pd.DataFrame({
                'MATNR': ['10', '11', '12', '13', '14', '15', '19'],
                'MTART': ['ZNVM', 'ZNVM', 'ZNVM', 'ZFG', 'ZNVM', 'ZNVM', 'ZNVM'],
            }),
            'MAKT': self.makt,
        }
        result = evaluate_rpconf_160_4(
            marc,
            'MTVFP',
            lambda name: tables.get(name, pd.DataFrame()),
        )
        self._assert_result(result, 2, 1)
        self.assertEqual(1, result['stats']['skipped_empty_mtvfp'])
        self.assertEqual(['02', 'KP'], list(result['df']['MTVFP']))
        self.assertEqual([True, False], list(result['ok_mask']))
        self.assertNotIn('1000', set(result['df']['WERKS'].astype(str)))
        self.assertNotIn('4100', set(result['df']['WERKS'].astype(str)))

    def test_rpc160_4_applies_abp_without_spras(self):
        marc = pd.DataFrame({
            'MATNR': ['10', '11', '12'],
            'MTVFP': ['02', 'KP', '02'],
            'WERKS': ['3600', '3600', '3600'],
        })
        tables = {
            'MARA': pd.DataFrame({'MATNR': ['10', '11', '12'], 'MTART': ['ZNVM', 'ZNVM', 'ZNVM']}),
            'MAKT': pd.DataFrame({
                'MATNR': ['10', '11', '12'],
                'MAKTX': ['COLA RU', 'ABP COLA RU', 'RUSSIA'],
            }),
        }
        result = evaluate_rpconf_160_4(
            marc,
            'MTVFP',
            lambda name: tables.get(name, pd.DataFrame()),
        )
        self._assert_result(result, 2, 0)
        self.assertEqual(['10', '12'], list(result['df']['MATNR'].astype(str)))

    def test_rpc148_1_skips_blocked_mmsta_and_uses_mara_name(self):
        marc = pd.DataFrame({
            'MATNR': ['10', '11', '12', '13', '14', '15', '16', '17'],
            'WERKS': ['3600', '3600', '3800', '3900', '3600', '3600', '4100', '3600'],
            'MMSTA': ['01', '99', '98', '97', '01', '01', '01', '01'],
            'MAABC': [None, None, None, None, 'A', None, None, None],
        })
        mara = pd.DataFrame({
            'MATNR': ['10', '11', '12', '13', '14', '15', '16', '17'],
            'MTART': ['ZFG', 'ZFG', 'ZFGS', 'ZFGC', 'ZNVM', 'ZFG', 'ZFG', 'ZFG'],
            'MAKTX': ['COLA RU', 'COLA RU', 'COLA RU', 'COLA RU', 'WATER RU', 'ABP SYRUP RU', 'COLA RU', 'RUSSIA'],
        })
        result = evaluate_rpcomp_148_1(
            marc,
            'MAABC',
            lambda name: {'MARA': mara}.get(name, pd.DataFrame()),
        )
        self._assert_result(result, 3, 2)
        self.assertEqual(['10', '14', '17'], list(result['df']['MATNR'].astype(str)))
        self.assertEqual(['ZFG', 'ZNVM', 'ZFG'], list(result['df']['LOOKUP_MATERIAL_TYPE']))
        self.assertEqual([False, True, False], list(result['ok_mask']))

    def test_rpccomp_284_1_applies_ru_abp_and_type(self):
        marc = pd.DataFrame({
            'MATNR': ['10', '11', '12', '13', '14', '19'],
            'WERKS': ['3600', '3600', '3600', '4100', '3600', '3600'],
            'DISMM': [None, 'ND', None, None, None, None],
        })
        tables = {
            'MARA': pd.DataFrame({
                'MATNR': ['10', '11', '12', '13', '14', '19'],
                'MTART': ['ZFG', 'ZFG', 'ZCDN', 'ZFG', 'ZFG', 'ZFG'],
            }),
            'MAKT': pd.DataFrame({
                'MATNR': ['10', '11', '12', '13', '14', '19'],
                'MAKTX': ['COLA RU', 'COLA RU', 'COLA RU', 'COLA RU', 'RUSSIA', 'ABP COLA RU'],
            }),
        }
        result = evaluate_rpcomp_284_1(marc, 'DISMM', lambda name: tables.get(name, pd.DataFrame()))
        self._assert_result(result, 3, 2)
        self.assertEqual(['10', '11', '14'], list(result['df']['MATNR'].astype(str)))
        self.assertEqual([False, True, False], list(result['ok_mask']))

    def test_rpccomp_288_1_applies_the_same_description_filters(self):
        marc = pd.DataFrame({
            'MATNR': ['10', '11', '12'],
            'WERKS': ['3600', '3800', '3600'],
            'BESKZ': [None, 'F', None],
        })
        tables = {
            'MARA': pd.DataFrame({
                'MATNR': ['10', '11', '12'],
                'MTART': ['ZFG', 'ZFG', 'ZWST'],
            }),
            'MAKT': pd.DataFrame({
                'MATNR': ['10', '11', '12'],
                'MAKTX': ['COLA RU', 'WATER RU', 'COLA RU'],
            }),
        }
        result = evaluate_rpcomp_288_1(marc, 'BESKZ', lambda name: tables.get(name, pd.DataFrame()))
        self._assert_result(result, 2, 1)
        self.assertEqual(['10', '11'], list(result['df']['MATNR'].astype(str)))
        self.assertEqual([False, True], list(result['ok_mask']))

    def test_rpc284_1_skips_empty_dismm(self):
        marc = pd.DataFrame({
            'MATNR': ['10', '11', '12', '13', '14', '15'],
            'DISMM': ['ND', None, 'PD', 'X0', 'ND', 'VB'],
            'MMSTA': ['99', '99', '99', '99', '01', '99'],
            'Plnt': ['3600', '3801', '3900', '36', '3899', '4100'],
        })
        tables = {
            'MARA': pd.DataFrame({
                'MATNR': ['10', '11', '12', '13', '14', '15'],
                'MTART': ['ZFG', 'ZFG', 'ZFG', 'ZFG', 'ZFG', 'ZPAL'],
                'MSTAE': ['99', '99', '99', '01', '99', '99'],
            }),
            'MAKT': self.makt,
        }
        result = evaluate_rpconf_284_1(
            marc,
            'DISMM',
            lambda name: tables.get(name, pd.DataFrame()),
        )
        self._assert_result(result, 3, 1)
        self.assertEqual(1, result['stats']['skipped_empty_dismm'])
        self.assertEqual(['ND', 'PD', 'X0'], list(result['df']['DISMM']))
        self.assertEqual([True, False, True], list(result['ok_mask']))

    def test_rpc284_2_skips_empty_dismm(self):
        marc = pd.DataFrame({
            'MATNR': ['10', '11', '12', '13', '14'],
            'DISMM': ['ZB', None, 'X0', 'PD', 'ND'],
            'MMSTA': ['99', '99', '99', '99', '01'],
            'WERKS': ['3600.0', '3800', '3900', '3610', '49'],
        })
        tables = {
            'MARA': pd.DataFrame({
                'MATNR': ['10', '11', '12', '13', '14'],
                'MTART': ['ZSPS', 'ZSPS', 'ZSPS', 'ZFG', 'ZSPS'],
            }),
            'MAKT': self.makt,
        }
        result = evaluate_rpconf_284_2(
            marc,
            'DISMM',
            lambda name: tables.get(name, pd.DataFrame()),
        )
        self._assert_result(result, 2, 1)
        self.assertEqual(1, result['stats']['skipped_empty_dismm'])
        self.assertEqual(['ZB', 'X0'], list(result['df']['DISMM']))
        self.assertEqual([True, False], list(result['ok_mask']))

    def test_rpc284_2_empty_scope_is_success_without_rows(self):
        marc = pd.DataFrame({
            'MATNR': ['10'],
            'DISMM': ['ZB'],
            'MMSTA': ['01'],
            'WERKS': ['3600'],
        })
        tables = {
            'MARA': pd.DataFrame({'MATNR': ['10'], 'MTART': ['ZFG']}),
            'MAKT': pd.DataFrame({'MATNR': ['10'], 'MAKTX': ['COLA RU']}),
        }
        result = evaluate_rpconf_284_2(marc, 'DISMM', lambda name: tables.get(name, pd.DataFrame()))
        self.assertTrue(result['no_rows_after_filters'])
        self.assertEqual(0, len(result['df']))
        self.assertIn('ZSPS', result['skip_reason'])


class MarcMatnrScopeTests(unittest.TestCase):
    def test_keeps_only_materials_present_in_marc(self):
        marc = pd.DataFrame({'MATNR': ['000000000000000010', '20', '000000000000000010']})
        allowed = marc_matnr_key_set(marc)
        mara = pd.DataFrame({'MATNR': ['10', '30', '000000000000000020'], 'MTART': ['ZFG', 'ZCDN', 'ZNVM']})
        scoped, col, reason = filter_frame_to_marc_matnrs(mara, 'MARA', allowed)
        self.assertEqual('MATNR', col)
        self.assertIsNone(reason)
        self.assertEqual(['10', '000000000000000020'], list(scoped['MATNR']))

    def test_ausp_is_not_limited_to_marc_matnr(self):
        allowed = marc_matnr_key_set(pd.DataFrame({'MATNR': ['15']}))
        ausp = pd.DataFrame({'OBJEK': ['000000000000000015', '99'], 'ATWRT': ['A', 'B']})
        scoped, col, reason = filter_frame_to_marc_matnrs(ausp, 'AUSP 829.861', allowed)
        self.assertIsNone(col)
        self.assertIsNone(reason)
        self.assertEqual(['000000000000000015', '99'], list(scoped['OBJEK']))


class MvkeCompletenessTests(unittest.TestCase):
    def setUp(self):
        self.mara = pd.DataFrame({
            'MATNR': ['10', '20', '30', '40'],
            'MTART': ['ZFG', 'ZRW', 'ZFG', 'ZNVM'],
            'MATKL': ['100', '100', '1110000', '100'],
        })
        self.makt = pd.DataFrame({
            'MATNR': ['10', '20', '30', '40'],
            'SPRAS': ['E', 'E', 'E', 'E'],
            'MAKTX': ['COKE RU', 'WATER RU', 'ABP COKE RU', 'JUICE RU'],
        })

    def _load(self, name):
        return {'MARA': self.mara, 'MAKT': self.makt}.get(name, pd.DataFrame())

    def test_ktgrm_flags_empty_outside_technical_sales_org(self):
        mvke = pd.DataFrame({
            'MATNR': ['10', '10', '20', '30', '40'],
            'VKORG': ['3600', '0001', '3900', '3600', '3600'],
            'KTGRM': [None, None, '01', None, None],
        })
        result = evaluate_rpcomp_149_1(mvke, 'KTGRM', self._load)
        self.assertIsNone(result['skip_reason'])
        self.assertEqual(['10', '20', '40'], list(result['df']['MATNR']))
        self.assertEqual([False, True, False], list(result['ok_mask']))

    def test_zz_kondm_uses_hierarchy_prefix_on_technical_sales_org(self):
        mvke = pd.DataFrame({
            'MATNR': ['10', '10', '20', '30'],
            'VKORG': ['0001', '0001', '0001', '3600'],
            'VTWEG': ['01', '01', '01', '01'],
            'PRODH': ['01010012001XXXX', '010100120832085', '0206008999', '01010012001'],
            'ZZ_KONDM': [None, 'SS', None, None],
        })
        result = evaluate_rpcomp_153_1(mvke, 'ZZ_KONDM', self._load)
        self.assertIsNone(result['skip_reason'])
        self.assertEqual(['10', '10'], list(result['df']['MATNR']))
        self.assertEqual([False, True], list(result['ok_mask']))

    def test_mtpos_is_required_for_every_type_except_zcds(self):
        mara = pd.DataFrame({
            'MATNR': ['10', '30', '50'],
            'MTART': ['ZFG', 'ZFG', 'ZCDS'],
            'MATKL': ['100', '1110000', '100'],
        })
        makt = pd.DataFrame({
            'MATNR': ['10', '30', '50'],
            'SPRAS': ['E', 'E', 'E'],
            'MAKTX': ['COKE RU', 'ABP COKE RU', 'SPARE RU'],
        })
        mvke = pd.DataFrame({
            'MATNR': ['10', '10', '30', '50'],
            'MTPOS': [None, 'NORM', None, None],
        })

        def load(name):
            return {'MARA': mara, 'MAKT': makt}.get(name, pd.DataFrame())

        result = evaluate_rpcomp_199_1(mvke, 'MTPOS', load)
        self.assertIsNone(result['skip_reason'])
        self.assertEqual(['10', '10'], list(result['df']['MATNR']))
        self.assertEqual([False, True], list(result['ok_mask']))

    def test_kondm_uses_the_same_technical_sales_org_scope(self):
        mvke = pd.DataFrame({
            'MATNR': ['10', '10', '20', '30'],
            'VKORG': ['0001', '0001', '0001', '3600'],
            'VTWEG': ['01', '01', '01', '01'],
            'PRODH': ['01010012001XXXX', '010100120832085', '0206008999', '01010012001'],
            'KONDM': [None, '01', None, None],
        })
        result = evaluate_rpcomp_252_1(mvke, 'KONDM', self._load)
        self.assertIsNone(result['skip_reason'])
        self.assertEqual(['10', '10'], list(result['df']['MATNR']))
        self.assertEqual([False, True], list(result['ok_mask']))

    def test_mvgr3_covers_finished_goods_and_listed_semi_groups(self):
        mara = pd.DataFrame({
            'MATNR': ['10', '20', '30', '40'],
            'MTART': ['ZFG', 'ZSF', 'ZNVL', 'ZSTL'],
            'MATKL': ['100', '1001009', '999', '1003012'],
        })
        makt = pd.DataFrame({
            'MATNR': ['10', '20', '30', '40'],
            'SPRAS': ['E', 'E', 'E', 'E'],
            'MAKTX': ['ABP COKE RU', 'SEMI RU', 'OTHER RU', 'SERVICE RU'],
        })
        mvke = pd.DataFrame({
            'MATNR': ['10', '20', '30', '40'],
            'MVGR3': [None, None, 'CAN', None],
        })

        def load(name):
            return {'MARA': mara, 'MAKT': makt}.get(name, pd.DataFrame())

        result = evaluate_rpcomp_262_1(mvke, 'MVGR3', load)
        self.assertIsNone(result['skip_reason'])
        self.assertEqual(['10', '20'], list(result['df']['MATNR']))
        self.assertEqual([False, False], list(result['ok_mask']))

    def test_mvgr4_uses_finished_goods_and_group_1003012(self):
        mara = pd.DataFrame({
            'MATNR': ['10', '20', '30'],
            'MTART': ['ZFG', 'ZNVL', 'ZNVL'],
            'MATKL': ['100', '1003012', '1001009'],
        })
        mvke = pd.DataFrame({
            'MATNR': ['10', '20', '30'],
            'MVGR4': [None, '01', None],
        })
        makt = pd.DataFrame({
            'MATNR': ['10', '20', '30'],
            'MAKTX': ['COKE RU', 'WATER RU', 'JUICE RU'],
        })

        def load(name):
            return {'MARA': mara, 'MAKT': makt}.get(name, pd.DataFrame())

        result = evaluate_rpcomp_263_1(mvke, 'MVGR4', load)
        self.assertIsNone(result['skip_reason'])
        self.assertEqual(['10', '20'], list(result['df']['MATNR']))
        self.assertEqual([False, True], list(result['ok_mask']))

    def test_znvm_mtpos_allows_norm_zfgr_zcvi_zfgm(self):
        mara = pd.DataFrame({
            'MATNR': ['10', '20'],
            'MTART': ['ZNVM', 'ZNVM'],
            'MATKL': ['100', '100'],
        })
        makt = pd.DataFrame({
            'MATNR': ['10', '20'],
            'MAKTX': ['COLA RU', 'COLA RU'],
        })
        mvke = pd.DataFrame({
            'MATNR': ['10', '20'],
            'MTPOS': ['NORM', 'LEIS'],
        })

        def load(name):
            return {'MARA': mara, 'MAKT': makt}.get(name, pd.DataFrame())

        result = evaluate_rpconf_199_6(mvke, 'MTPOS', load)
        self.assertIsNone(result['skip_reason'])
        self.assertEqual([True, False], list(result['ok_mask']))

    def _run(self, mvke, rule_code, column, tables):
        work = mvke.copy()
        if 'VMSTA' not in work.columns:
            work['VMSTA'] = ''
        tables = dict(tables)
        tables.setdefault('MVKE', work)

        def load(name):
            return tables.get(name, pd.DataFrame())
        return evaluate_material_rule(work, 'MVKE', rule_code, column, load)

    def test_pack_size_ss_ms_uses_volume_from_description(self):
        tables = {
            'MARA': pd.DataFrame({
                'MATNR': ['10', '20', '30'],
                'MTART': ['ZFG', 'ZFG', 'ZFG'],
                'MATKL': ['100', '100', '100'],
            }),
            'MAKT': pd.DataFrame({
                'MATNR': ['10', '20', '30'],
                'MAKTX': ['COLA 330ML RU', 'COLA 1000ML RU', 'COLA ZZ RU'],
            }),
        }
        mvke = pd.DataFrame({
            'MATNR': ['10', '20', '30', '30'],
            'VKORG': ['0001', '0001', '0001', '0001'],
            'VTWEG': ['01', '01', '01', '01'],
            'PRODH': ['01010012001XXXX', '01010012001XXXX', '01010012001XXXX', '01010012001XXXX'],
            'MVGR3': ['CAN', 'CAN', 'CAN', 'OTH'],
            'MVGR4': ['01', '01', 'ZZ', 'ZZ'],
            'ZZ_KONDM': ['SS', 'MS', 'SS', 'MS'],
        })
        small = self._run(mvke.iloc[[0]], 'RPCONF_153.2', 'ZZ_KONDM', tables)
        large = self._run(mvke.iloc[[1]], 'RPCONF_153.2', 'ZZ_KONDM', tables)
        bulk = self._run(mvke.iloc[[2]], 'RPCONF_153.2', 'ZZ_KONDM', tables)
        other = self._run(mvke.iloc[[3]], 'RPCONF_153.2', 'ZZ_KONDM', tables)
        self.assertEqual([True], list(small['ok_mask']))
        self.assertEqual([True], list(large['ok_mask']))
        self.assertEqual([True], list(bulk['ok_mask']))
        self.assertEqual([True], list(other['ok_mask']))
        wrong = self._run(mvke.iloc[[0]].assign(ZZ_KONDM='MS'), 'RPCONF_153.2', 'ZZ_KONDM', tables)
        self.assertEqual([False], list(wrong['ok_mask']))

    def test_price_group_for_bulk_pack_does_not_need_coffee(self):
        tables = {
            'MARA': pd.DataFrame({'MATNR': ['10', '20'], 'MTART': ['ZFG', 'ZFG'], 'MATKL': ['100', '100']}),
            'MAKT': pd.DataFrame({'MATNR': ['10', '20'], 'MAKTX': ['COLA RU', 'COLA RU']}),
        }
        mvke = pd.DataFrame({
            'MATNR': ['10', '20', '30', '40'],
            'VKORG': ['0001', '0001', '0001', '0001'],
            'VTWEG': ['01', '01', '01', '01'],
            'PRODH': ['01010012001XXXX', '01010012001XXXX', '01010012001XXXX', '01010012001XXXX'],
            'MVGR3': ['TNK', 'TNK', 'CAN', 'TNK'],
            'MVGR4': ['01', '01', '01', '01'],
            'ZZ_KONDM': ['SS', 'SS', 'SS', 'SS'],
            'KONDM': ['03', '04', '03', '03'],
        })
        tables['MARA'] = pd.DataFrame({
            'MATNR': ['10', '20', '30', '40'],
            'MTART': ['ZFG', 'ZFG', 'ZFG', 'ZFG'],
            'MATKL': ['100', '100', '100', '100'],
        })
        tables['MAKT'] = pd.DataFrame({
            'MATNR': ['10', '20', '30', '40'],
            'MAKTX': ['COLA RU', 'COLA RU', 'COLA RU', 'ABP COLA RU'],
        })
        result = self._run(mvke, 'RPCONF_252.1', 'KONDM', tables)
        self.assertIsNone(result['skip_reason'])
        self.assertEqual(['10', '20'], list(result['df']['MATNR']))
        self.assertEqual([True, False], list(result['ok_mask']))

    def test_finished_goods_description_contains_pack_type(self):
        tables = {
            'MARA': pd.DataFrame({
                'MATNR': ['10', '20'],
                'MTART': ['ZFG', 'ZFG'],
                'MATKL': ['100', '100'],
                'MTPOS_MARA': ['NORM', 'NORM'],
            }),
            'MAKT': pd.DataFrame({'MATNR': ['10', '20'], 'MAKTX': ['COLA PET 1L RU', 'COLA PET 1L RU']}),
        }
        mvke = pd.DataFrame({
            'MATNR': ['10', '20'],
            'PRODH': ['01010012001XXXX', '01010012001XXXX'],
            'MVGR3': ['PET', 'CAN'],
        })
        result = self._run(mvke, 'RPCONF_262.5', 'MVGR3', tables)
        self.assertEqual([True, False], list(result['ok_mask']))

    def test_description_contains_pack_volume_from_groes(self):
        tables = {
            'MARA': pd.DataFrame({
                'MATNR': ['10', '20', '30', '40', '50'],
                'MTART': ['ZFG', 'ZFG', 'ZFG', 'ZFG', 'ZFG'],
                'MATKL': ['100', '100', '100', '100', '100'],
                'GROES': ['330ML', '330ML', '', '', '330ML'],
                'VOLUM': ['', '', '0.33', '', ''],
                'VOLEH': ['', '', 'L', '', ''],
                'MTPOS_MARA': ['NORM', 'NORM', 'NORM', 'NORM', 'NORM'],
            }),
            'MAKT': pd.DataFrame({
                'MATNR': ['10', '20', '30', '40', '50'],
                'MAKTX': ['COLA 330ML RU', 'COLA PET RU', 'COLA 330 ML RU', 'ABP COLA 330ML RU', 'COLA 330ML RU'],
            }),
        }
        mvke = pd.DataFrame({
            'MATNR': ['10', '20', '30', '40', '50'],
            'VKORG': ['0001', '0001', '0001', '0001', '3600'],
            'VTWEG': ['01', '01', '01', '01', '01'],
            'PRODH': ['01010012001XXXX'] * 5,
            'MVGR4': ['01', '01', '033', '033', '01'],
        })
        result = self._run(mvke, 'RPCONF_263.5', 'MVGR4', tables)
        self.assertEqual(['10', '20', '30', '50'], list(result['df']['MATNR']))
        self.assertEqual([True, False, True, True], list(result['ok_mask']))

    def test_prodh_must_match_inside_one_sales_org_and_the_ban(self):
        tables = {
            'MARA': pd.DataFrame({
                'MATNR': ['10', '11', '99', '98'],
                'MTART': ['ZFG', 'ZFG', 'ZFG', 'ZFG'],
                'MATKL': ['100', '100', '100', '100'],
                'WRKST': ['99', '98', '', ''],
            }),
            'MAKT': pd.DataFrame({
                'MATNR': ['10', '11', '99', '98'],
                'MAKTX': ['COLA RU', 'WATER RU', 'BAN RU', 'OTHER RU'],
            }),
        }
        same = self._run(pd.DataFrame({
            'MATNR': ['10', '10'],
            'VKORG': ['3600', '3600'],
            'VTWEG': ['01', '04'],
            'PRODH': ['01010012001XXXX', '01010012001XXXX'],
        }), 'RPCONF_290.3', 'PRODH', tables)
        different = self._run(pd.DataFrame({
            'MATNR': ['11', '11'],
            'VKORG': ['3600', '3600'],
            'VTWEG': ['01', '04'],
            'PRODH': ['01010012001XXXX', '01010012015YYYY'],
        }), 'RPCONF_290.3', 'PRODH', tables)
        self.assertEqual([True, True], list(same['ok_mask']))
        self.assertEqual([False, False], list(different['ok_mask']))
        ban = self._run(pd.DataFrame({
            'MATNR': ['10', '99', '11', '98'],
            'VKORG': ['3600', '3600', '3600', '3600'],
            'VTWEG': ['01', '01', '01', '01'],
            'PRODH': ['AAA', 'AAA', 'BBB', 'CCC'],
        }), 'RPCONF_290.4', 'PRODH', tables)
        self.assertEqual(['10', '11'], list(ban['df']['MATNR']))
        self.assertEqual([True, False], list(ban['ok_mask']))

    def test_brand_outside_technical_sales_org_matches_0001_and_ban(self):
        tables = {
            'MARA': pd.DataFrame({
                'MATNR': ['10', '99'],
                'MTART': ['ZRW', 'ZFG'],
                'MATKL': ['1001004', '100'],
                'WRKST': ['99', ''],
            }),
            'MAKT': pd.DataFrame({'MATNR': ['10', '99'], 'MAKTX': ['COLA RU', 'BAN RU']}),
        }
        mvke = pd.DataFrame({
            'MATNR': ['10', '10', '10', '99', '99'],
            'VKORG': ['0001', '3600', '3800', '0001', '0001'],
            'VTWEG': ['01', '01', '01', '01', '01'],
            'MVGR1': ['BB', 'BB', 'XX', 'BB', 'CC'],
            'MVGR3': ['CAN', 'CAN', 'CAN', 'CAN', 'CAN'],
            'PRODH': ['H1', 'H1', 'H1', 'H1', 'H1'],
        })
        flavour = self._run(pd.DataFrame({
            'MATNR': ['10', '10'],
            'VKORG': ['0001', '3600'],
            'VTWEG': ['01', '01'],
            'MVGR2': ['F1', 'F2'],
            'MVGR3': ['CAN', 'CAN'],
            'PRODH': ['H1', 'H1'],
        }), 'RPCONF_65.2', 'MVGR2', tables)
        self.assertIn('LOOKUP_MATERIAL_DESCRIPTION', flavour['df'].columns)
        self.assertTrue(all('RU' in str(v) for v in flavour['df']['LOOKUP_MATERIAL_DESCRIPTION']))
        no_ru = {
            'MARA': pd.DataFrame({
                'MATNR': ['10'],
                'MTART': ['ZRW'],
                'MATKL': ['1001004'],
                'WRKST': [''],
            }),
            'MAKT': pd.DataFrame({'MATNR': ['10'], 'MAKTX': ['COLA']}),
        }
        without_ru = self._run(pd.DataFrame({
            'MATNR': ['10', '10'],
            'VKORG': ['0001', '3600'],
            'VTWEG': ['01', '01'],
            'MVGR2': ['F1', 'F2'],
            'MVGR3': ['CAN', 'CAN'],
            'PRODH': ['H1', 'H1'],
        }), 'RPCONF_65.2', 'MVGR2', no_ru)
        self.assertFalse(without_ru.get('no_rows_after_filters'))
        self.assertEqual(['0001', '3600'], list(without_ru['df']['VKORG']))
        finished = {
            'MARA': pd.DataFrame({
                'MATNR': ['10', '99'],
                'MTART': ['ZFG', 'ZFG'],
                'MATKL': ['100', '100'],
                'WRKST': ['99', ''],
            }),
            'MAKT': pd.DataFrame({'MATNR': ['10', '99'], 'MAKTX': ['COLA RU', 'BAN RU']}),
        }
        ban = self._run(pd.DataFrame({
            'MATNR': ['10', '99'],
            'VKORG': ['0001', '0001'],
            'VTWEG': ['01', '01'],
            'MVGR3': ['CAN', 'PET'],
            'PRODH': ['01010012001XXXX', '01010012001XXXX'],
        }), 'RPCONF_262.6', 'MVGR3', finished)
        self.assertEqual(['10'], list(ban['df']['MATNR']))
        self.assertEqual([False], list(ban['ok_mask']))


class CatalogMvkeScopeTests(unittest.TestCase):
    def test_ktgrm_and_mvgr3_skip_types_removed_from_the_catalog(self):
        mara = pd.DataFrame({
            'MATNR': ['10', '20', '30'],
            'MTART': ['ZFG', 'ZFGA', 'ZRE'],
            'MATKL': ['100', '100', '100'],
        })
        makt = pd.DataFrame({
            'MATNR': ['10', '20', '30'],
            'MAKTX': ['COLA', 'ASSET', 'RETURN'],
        })

        def load(name):
            return {'MARA': mara, 'MAKT': makt}.get(name, pd.DataFrame())

        ktgrm = evaluate_rpcomp_149_1(pd.DataFrame({
            'MATNR': ['10', '20', '30'],
            'VKORG': ['3600', '3600', '3600'],
            'KTGRM': [None, None, None],
        }), 'KTGRM', load)
        self.assertEqual(['10'], list(ktgrm['df']['MATNR']))
        mvgr3 = evaluate_rpcomp_262_1(pd.DataFrame({
            'MATNR': ['10', '20'],
            'MVGR3': [None, None],
        }), 'MVGR3', load)
        self.assertEqual(['10'], list(mvgr3['df']['MATNR']))

    def test_brand_keeps_filled_group_1001022_and_drops_the_empty_one(self):
        mara = pd.DataFrame({
            'MATNR': ['10', '20', '30'],
            'MTART': ['ZRW', 'ZRW', 'ZFGA'],
            'MATKL': ['1001022', '1001024', '100'],
        })
        makt = pd.DataFrame({'MATNR': ['10', '20', '30'], 'MAKTX': ['RAW', 'RAW', 'ASSET']})

        def load(name):
            return {'MARA': mara, 'MAKT': makt}.get(name, pd.DataFrame())

        result = evaluate_rpcomp_30_1(pd.DataFrame({
            'MATNR': ['10', '10', '20', '30'],
            'MVGR1': [None, 'BB', None, None],
            'MVGR3': ['CAN', 'CAN', 'CAN', 'CAN'],
        }), 'MVGR1', load)
        self.assertEqual(['10', '20'], list(result['df']['MATNR']))
        self.assertEqual([True, False], list(result['ok_mask']))


class EmptyMaraMmstaFilterTests(unittest.TestCase):
    def test_filled_mmsta_drops_the_material_from_every_table(self):
        mara = pd.DataFrame({
            'MATNR': ['10', '20'],
            'MTART': ['ZFG', 'ZFG'],
            'MATKL': ['100', '100'],
            'MEINS': ['CS', 'CS'],
            'MTPOS_MARA': ['NORM', 'NORM'],
            'MMSTA': ['', '99'],
        })
        makt = pd.DataFrame({'MATNR': ['10', '20'], 'MAKTX': ['COLA', 'WATER']})

        mvke = pd.DataFrame({
            'MATNR': ['10', '20'],
            'VKORG': ['0001', '0001'],
            'VTWEG': ['01', '01'],
            'MTPOS': ['NORM', 'NORM'],
            'VMSTA': ['', ''],
        })

        def load(name):
            return {'MARA': mara, 'MAKT': makt, 'MVKE': mvke}.get(name, pd.DataFrame())

        result = evaluate_material_rule(mvke, 'MVKE', 'RPCOMP_199.1', 'MTPOS', load)
        self.assertEqual(['10'], list(result['df']['MATNR']))
        mara_rule = evaluate_material_rule(mara, 'MARA', 'RPCONF_166.1', 'MEINS', load)
        self.assertEqual(['10'], list(mara_rule['df']['MATNR']))

    def test_filled_mstae_drops_the_material_when_mara_has_no_mmsta(self):
        mara = pd.DataFrame({
            'MATNR': ['10', '20'],
            'MTART': ['ZFG', 'ZFG'],
            'MEINS': ['ST', 'ST'],
            'MSTAE': ['', '99'],
        })
        makt = pd.DataFrame({'MATNR': ['10', '20'], 'MAKTX': ['COLA', 'WATER']})

        mvke = pd.DataFrame({
            'MATNR': ['10', '20'],
            'VKORG': ['0001', '0001'],
            'VTWEG': ['01', '01'],
            'VMSTA': ['', ''],
        })

        def load(name):
            return {'MARA': mara, 'MAKT': makt, 'MVKE': mvke}.get(name, pd.DataFrame())

        mara_rule = evaluate_material_rule(mara, 'MARA', 'RPCONF_166.1', 'MEINS', load)
        self.assertEqual(['10'], list(mara_rule['df']['MATNR']))
        self.assertEqual([False], list(mara_rule['ok_mask']))

    def test_blocked_vmsta_03_and_99_drop_the_material(self):
        mara = pd.DataFrame({
            'MATNR': ['10', '20', '30'],
            'MTART': ['ZFG', 'ZFG', 'ZFG'],
            'MEINS': ['ST', 'ST', 'ST'],
            'MSTAE': ['', '', ''],
        })
        makt = pd.DataFrame({'MATNR': ['10', '20', '30'], 'MAKTX': ['COLA', 'WATER', 'JUICE']})
        mvke = pd.DataFrame({
            'MATNR': ['10', '20', '30'],
            'VKORG': ['0001', '0001', '0001'],
            'VTWEG': ['01', '01', '01'],
            'MTPOS': ['NORM', 'NORM', 'NORM'],
            'VMSTA': ['', '03', '99'],
        })

        def load(name):
            return {'MARA': mara, 'MAKT': makt, 'MVKE': mvke}.get(name, pd.DataFrame())

        mara_rule = evaluate_material_rule(mara, 'MARA', 'RPCONF_166.1', 'MEINS', load)
        self.assertEqual(['10'], list(mara_rule['df']['MATNR']))
        self.assertEqual([False], list(mara_rule['ok_mask']))
        mvke_rule = evaluate_material_rule(mvke, 'MVKE', 'RPCOMP_199.1', 'MTPOS', load)
        self.assertTrue(mvke_rule['df'].empty or list(mvke_rule['df']['MATNR']) == ['10'])


class SmallScopeCommentTests(unittest.TestCase):
    def test_small_scope_names_the_rule_condition_and_the_funnel(self):
        stats = {'input': 228306, 'after_ru': 2140, 'after_abp': 2140, 'evaluated': 13}
        brand = format_small_scope_comment('RPCONF_30.5', stats)
        flavour = format_small_scope_comment('RPCONF_65.2', {**stats, 'evaluated': 35})
        wide = format_small_scope_comment('RPCONF_30.5', {**stats, 'evaluated': 737})
        self.assertIn('13', brand)
        self.assertIn('228 306', brand)
        self.assertIn('2 140', brand)
        self.assertIn('вне сбытовой 0001', brand)
        self.assertIn('35', flavour)
        self.assertIn('сверки с 0001 нет', flavour)
        self.assertNotIn('вне сбытовой 0001', flavour)
        self.assertNotIn('сверки с 0001 нет', brand)
        self.assertEqual('', wide)

    def test_error_rows_get_english_material_name_from_makt(self):
        makt = pd.DataFrame({
            'MATNR': ['00010', '10', '20'],
            'SPRAS': ['R', 'E', 'E'],
            'MAKTX': ['КОЛА', 'COLA EN', 'WATER EN'],
        })
        lookup = material_description_lookup(makt)
        self.assertEqual('COLA EN', lookup['10'])
        marc_errors = pd.DataFrame({'MATNR': ['00000000010', '20'], 'WERKS': ['3601', '3801']})
        named = attach_material_description_to_errors(marc_errors, lookup)
        self.assertEqual(['COLA EN', 'WATER EN'], list(named['LOOKUP_MATERIAL_DESCRIPTION']))
        ausp_errors = pd.DataFrame({'OBJEK': ['10'], 'ATWRT': ['ABC']})
        ausp_named = attach_material_description_to_errors(ausp_errors, lookup)
        self.assertEqual(['COLA EN'], list(ausp_named['LOOKUP_MATERIAL_DESCRIPTION']))
        equipment_errors = pd.DataFrame({
            'OBJEK': ['131666'],
            '_matnr': ['00000000000080002580'],
        })
        lookup_eq = dict(lookup)
        lookup_eq['80002580'] = 'COOLER MODEL'
        equipment_named = attach_material_description_to_errors(equipment_errors, lookup_eq)
        self.assertEqual(['COOLER MODEL'], list(equipment_named['LOOKUP_MATERIAL_DESCRIPTION']))
        already = pd.DataFrame({
            'MATNR': ['10', '20'],
            'LOOKUP_MATERIAL_DESCRIPTION': ['KEEP', ''],
        })
        filled = attach_material_description_to_errors(already, lookup)
        self.assertEqual(['KEEP', 'WATER EN'], list(filled['LOOKUP_MATERIAL_DESCRIPTION']))

    def test_empty_scope_keeps_the_skip_reason(self):
        text = format_small_scope_comment(
            'RPCONF_65.3',
            {'input': 228306, 'after_ru': 2140, 'after_abp': 2140, 'evaluated': 0},
            'RPCONF_65.3: нет строк с BAN на той же сбытовой организации и канале',
        )
        self.assertIn('0', text)
        self.assertIn('BAN', text)
        self.assertIn('0001', text)


if __name__ == '__main__':
    unittest.main()
