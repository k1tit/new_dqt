"""Evaluators for Product Conformity rules based on dm_product_general."""
from __future__ import annotations

import json
import os
import re
from typing import Any, Callable, Optional, Sequence

import pandas as pd

MARA_RULE_CODES = frozenset({
    'RPCOMP_15.1',
    'RPCOMP_161.3',
    'RPCOMP_166.1',
    'RPCOMP_196.1',
    'RPCOMP_253.1',
    'RPCOMP_293.1',
    'RPCOMP_324.1',
    'RPCOMP_325.1',
    'RPCOMP_371.1',
    'RPCOMP_6.1',
    'RPCOMP_77.1',
    'RPCONF_15.1',
    'RPCONF_161.4',
    'RPCONF_166.1',
    'RPCONF_196.10',
    'RPCONF_196.11',
    'RPCONF_196.12',
    'RPCONF_196.13',
    'RPCONF_196.16',
    'RPCONF_253.16',
    'RPCONF_253.17',
    'RPCONF_253.4',
    'RPCONF_265.1',
    'RPCONF_293.1',
    'RPCONF_371.1',
    'RPCONF_371.5',
    'RPCONF_6.2',
    'RPCONF_77.1',
})
MAKT_RULE_CODES = frozenset({'RPCONF_225.4', 'RPCONF_225.5'})
AUSP_RULE_CODES = frozenset({'RPCOMP_53.1', 'RPCONF_53.1', 'RPCONF_53.2'})
MARC_RULE_CODES = frozenset({
    'RPCONF_160.4', 'RPCONF_284.1', 'RPCONF_284.2',
    'RPCOMP_148.1', 'RPCOMP_284.1', 'RPCOMP_288.1',
})
MVKE_RULE_CODES = frozenset({
    'RPCOMP_149.1', 'RPCOMP_153.1', 'RPCOMP_199.1', 'RPCOMP_252.1', 'RPCOMP_262.1',
    'RPCOMP_263.1', 'RPCOMP_264.1', 'RPCOMP_290.1', 'RPCOMP_30.1', 'RPCOMP_30.2',
    'RPCOMP_30.7', 'RPCOMP_65.1',
    'RPCONF_149.8', 'RPCONF_149.10', 'RPCONF_149.11', 'RPCONF_149.12',
    'RPCONF_199.6', 'RPCONF_199.7', 'RPCONF_199.8', 'RPCONF_199.9', 'RPCONF_199.10', 'RPCONF_199.11',
    'RPCONF_282.2', 'RPCONF_282.3', 'RPCONF_282.4', 'RPCONF_282.5', 'RPCONF_282.6',
    'RPCONF_290.1',
    'RPCONF_149.9', 'RPCONF_153.2', 'RPCONF_153.3', 'RPCONF_153.4', 'RPCONF_252.1',
    'RPCONF_262.3', 'RPCONF_262.5', 'RPCONF_262.6', 'RPCONF_263.2', 'RPCONF_263.5',
    'RPCONF_263.6', 'RPCONF_264.6', 'RPCONF_290.3', 'RPCONF_290.4', 'RPCONF_30.3',
    'RPCONF_30.4', 'RPCONF_30.5', 'RPCONF_30.6', 'RPCONF_65.2', 'RPCONF_65.3',
})
MVKE_PENDING_RULES = frozenset({
    'RPCONF_149.9', 'RPCONF_153.2', 'RPCONF_153.3', 'RPCONF_153.4', 'RPCONF_252.1',
    'RPCONF_262.3', 'RPCONF_262.5', 'RPCONF_262.6', 'RPCONF_263.2', 'RPCONF_263.5',
    'RPCONF_263.6', 'RPCONF_264.6', 'RPCONF_290.3', 'RPCONF_290.4', 'RPCONF_30.3',
    'RPCONF_30.4', 'RPCONF_30.5', 'RPCONF_30.6', 'RPCONF_65.2', 'RPCONF_65.3',
})
MATERIAL_RULE_CODES = MARA_RULE_CODES | MAKT_RULE_CODES | AUSP_RULE_CODES | MARC_RULE_CODES | MVKE_RULE_CODES
MATERIAL_BPP_AUSP_TABLE = 'AUSP 829.861'
MATERIAL_AUSP_TABLES = frozenset({
    'AUSP',
    'AUSP_EQUIPMENT',
    'AUSP_MATERIAL',
    'AUSP_CLASS',
    'AUSP_CLASSIFICATION',
    MATERIAL_BPP_AUSP_TABLE,
})
AUSP_TABLE_NAMES_SENTINEL = '__AUSP_TABLE_NAMES__'
CUSTOMER_AUSP_SLICES = frozenset({'AUSP_143', 'AUSP_148', 'AUSP_151', 'AUSP_601'})

FINISHED_GOODS_TYPES = frozenset({'ZFG', 'ZFGS', 'ZFGC', 'ZFGM', 'ZFGA', 'ZNVM'})
CONCENTRATE_KIT_TYPES = frozenset({'ZKIT'})
RAW_SEMI_TYPES = frozenset({'ZRW', 'ZRWT', 'ZSF', 'ZSFT', 'ZNVL'})
EAN_SCOPE_TYPES = frozenset({'ZFG', 'ZFGS', 'ZFGC'})
WEIGHT_SCOPE_TYPES = frozenset({'ZSF', 'ZRW', 'ZNVL'})
BPP_ATNAM = 'CCHBC_BPP_CODE'
BPP_ATINN_CODES = frozenset({'829', '868'})
EQUIPMENT_ATINN_CODES = frozenset({'24', '27', '30', '52'})
CUSTOMER_ATINN_CODES = frozenset({'143', '148', '151', '601'})
MATERIAL_AUSP_ATINN_BY_RULE = {
    'RPCOMP_53.1': BPP_ATINN_CODES,
    'RPCONF_53.1': BPP_ATINN_CODES,
    'RPCONF_53.2': BPP_ATINN_CODES,
}
BPP_MVGR_SKIP_MTPOS = frozenset({'ZCVP', 'ZSNK'})


def material_ausp_atinn_values(rule_code: str) -> frozenset[str]:
    rc = str(rule_code or '').strip().upper()
    return MATERIAL_AUSP_ATINN_BY_RULE.get(rc, frozenset())


def _format_atinn_list(values) -> str:
    vals = [str(v) for v in values if v]
    return ','.join(sorted(vals, key=lambda x: (0, int(x)) if x.isdigit() else (1, x)))


MTPOS_ALLOWED = {
    'RPCONF_196.10': {
        'ZNVL': frozenset({'NORM', 'ZWST'}),
        'ZKIT': frozenset({'NORM'}),
    },
    'RPCONF_196.11': {'ZSV': frozenset({'LEIS', 'ZLIS'})},
    'RPCONF_196.12': {'ZSTL': frozenset({'LEIS'})},
}

ERROR_DESCRIPTIONS = {
    'RPCOMP_53.1': 'ATWRT of CCHBC_BPP_CODE must be filled and not ZZZZZZZZZZ for MTART ZFG*.',
    'RPCOMP_15.1': 'EAN11 must be filled for MTART ZFG/ZFGS/ZFGC when MEINS is PC or CS.',
    'RPCOMP_161.3': 'BAN SKU must have WRKST, BPP and MVKE 0001/01 brand, flavour, pack type, pack size, sales unit and product hierarchy.',
    'RPCOMP_166.1': 'MEINS must be filled.',
    'RPCOMP_196.1': 'MTPOS_MARA must be filled.',
    'RPCOMP_253.1': 'MATKL must be filled when MTART is not ZSTL.',
    'RPCOMP_293.1': 'RMATP must be filled for MTART ZFG/ZFGS.',
    'RPCOMP_324.1': 'TEMPB must be filled for Finished Goods, and for ZSF with MATKL 1003012, except MATKL 1110000.',
    'RPCOMP_325.1': 'MHDHB must be filled and greater than 0 for Finished Goods.',
    'RPCOMP_371.1': 'GEWEI must be filled for Finished Goods, Concentrate KITs, Raw Material and Semi-FG, or MATKL 1004010.',
    'RPCOMP_6.1': 'BRGEW must be filled and greater than 0 for MTART ZSF/ZRW/ZNVL.',
    'RPCOMP_77.1': 'NTGEW must be filled and greater than 0 for MTART ZSF/ZRW/ZNVL.',
    'RPCONF_15.1': 'The same MARM EAN11 must not have two different conversion factors.',
    'RPCONF_161.4': 'SKU attributes must match the BAN material on MVKE 0001/01.',
    'RPCONF_166.1': 'MEINS must be CS or PC for MTART ZFG/ZFGS.',
    'RPCONF_196.10': 'MTPOS_MARA must be NORM/ZWST for ZNVL and NORM for ZKIT.',
    'RPCONF_196.11': 'MTPOS_MARA must be LEIS/ZLIS for MTART ZSV.',
    'RPCONF_196.12': 'MTPOS_MARA must be LEIS for MTART ZSTL.',
    'RPCONF_225.4': 'MAKTX must be uppercase.',
    'RPCONF_225.5': 'MAKTX must not start/end with whitespace or contain multiple consecutive whitespace characters.',
    'RPCONF_196.13': 'MTPOS_MARA must be ZSPS for MTART ZSPS on distribution channel 04.',
    'RPCONF_196.16': 'MTPOS_MARA must be ZCVI for ZFGC, MATKL 1111005, brand ZDY/Z0B and KTGRM F8.',
    'RPCONF_253.16': 'Material description must match the configured description of its material group.',
    'RPCONF_253.17': 'MATKL must be an allowed material group for the material type.',
    'RPCONF_253.4': 'MATKL for MTART ZFGC must be 1111005.',
    'RPCONF_265.1': 'MHDRZ must be less than or equal to MHDHB for Finished Goods.',
    'RPCONF_293.1': 'PAL conversion factor must match the reference packaging material.',
    'RPCONF_371.1': 'GEWEI must be KG for Finished Goods.',
    'RPCONF_371.5': 'GEWEI and NTGEW must match the material-group weight configuration.',
    'RPCONF_6.2': 'BRGEW must be greater than or equal to NTGEW for MTART ZNVL/ZSF/ZRW.',
    'RPCONF_77.1': 'NTGEW converted to grams must equal AUSP SPR_MM_WEIGHT for MTART ZSF/ZRW.',
    'RPCONF_53.1': 'AUSP 829.861 ATWRT of a ZFG* material (ATINN CCHBC_BPP_CODE, KLART=001) is not in CAWN_M/CAWNT_M ATWRT. Empty ATWRT and ZZZZZZZZZZ are out of scope.',
    'RPCONF_53.2': 'MVKE MVGR1-5 must equal the BPP brand, flavour, pack type, pack size and sales unit from ZMDM_BP_CODE and ZMDM_PACK_CODE.',
    'RPCONF_160.4': 'MTVFP must be 02 or Z2 for MTART ZNVM. Empty MTVFP is out of scope.',
    'RPCONF_284.1': 'DISMM must be ND when MARA.MSTAE=99, otherwise X0 or ND, for finished and semi-finished materials. Empty DISMM is out of scope.',
    'RPCONF_284.2': 'DISMM must be ZB, PD or ND for MTART ZSPS. Empty DISMM is out of scope.',
    'RPCOMP_148.1': 'MAABC must be filled for MTART ZFG/ZFGS/ZFGC/ZNVM when MMSTA is not 99, 98 or 97 and the MARA description is not ABP.',
    'RPCOMP_284.1': 'DISMM must be filled for the listed material types when the description has a standalone RU and is not ABP.',
    'RPCOMP_288.1': 'BESKZ must be filled for the listed material types when the description has a standalone RU and is not ABP.',
    'RPCOMP_149.1': 'KTGRM must be filled for the listed material types when VKORG is not 0001 and MATKL is not 1110000.',
    'RPCOMP_153.1': 'ZZ_KONDM must be filled for ZFG* on sales org 0001 and distribution channel 01 when the product hierarchy is in scope.',
    'RPCOMP_199.1': 'MTPOS must be filled when MTART is not ZCDS.',
    'RPCOMP_252.1': 'KONDM must be filled for ZFG* on sales org 0001 and distribution channel 01 when the product hierarchy is in scope.',
    'RPCOMP_262.1': 'MVGR3 must be filled for finished-goods types, and for ZSF/ZNVL when MATKL is 1001009 or 1003012.',
    'RPCOMP_263.1': 'MVGR4 must be filled for finished-goods types, and for ZSF/ZNVL when MATKL is 1003012.',
    'RPCOMP_264.1': 'MVGR5 must be filled for finished-goods types.',
    'RPCOMP_290.1': 'PRODH must be filled for finished goods, ZRW and ZSF.',
    'RPCOMP_30.1': 'MVGR1 must be filled for the finished-goods, syrup and raw-material scope.',
    'RPCOMP_65.1': 'MVGR2 must be filled for the finished-goods, syrup and raw-material scope.',
    'RPCONF_149.8': 'KTGRM must be 20 or 86 for MTART ZSPS when VKORG is not 0001 and MATKL is not 1110000.',
    'RPCONF_199.6': 'MTPOS must be NORM, ZFGR, ZCVI or ZFGM for MTART ZNVM.',
    'RPCONF_199.7': 'MTPOS must be ZEIS, LEIS, NORM, ZLIS or LEIC for MTART ZSV.',
    'RPCONF_199.8': 'MTPOS must be LEIS for MTART ZSTL.',
    'RPCONF_199.9': 'MTPOS must be ZSPS on channel 02 and ZCSM on channel 04 for MTART ZSPS.',
    'RPCONF_282.2': 'PRAT1 must be X when a finished-goods description contains (C).',
    'RPCONF_282.3': 'PRAT3 must be X for finished goods with brand CIJ and pack size 450.',
    'RPCONF_282.4': 'PRAT2 must be X for finished goods with brand CIJ and pack size 450.',
    'RPCONF_282.5': 'PRAT2 must be X for finished goods in the Russia core hierarchy and pack sizes.',
    'RPCONF_282.6': 'PRAT2 must be X for finished goods in the Russia core hierarchy and the wider pack-size list.',
    'RPCONF_290.1': 'PRODH must be 0205 for MTART ZSF and ZSFT.',
    'RPCONF_199.10': 'MTPOS must be NORM for MTART ZFG, ZFGS and ZFGC.',
    'RPCONF_199.11': 'MTPOS must be ZRAW for MTART ZRW and ZSF.',
    'RPCOMP_30.2': 'MVGR1 must be YYY for MTART ZMM and MATKL 1003004.',
    'RPCOMP_30.7': 'MVGR1 must be YYY, YA2 or YA3 for MTART ZMM and MATKL 1003003.',
    'RPCONF_149.10': 'KTGRM must be 35 for MTART ZRW when VKORG is not 0001 and MATKL is not 1110000.',
    'RPCONF_149.11': 'KTGRM must be C1 for MTART ZSF when VKORG is 3600 and MATKL is not 1110000.',
    'RPCONF_149.12': 'KTGRM must be 35 for MTART ZSF when VKORG is not 3600 and MATKL is not 1110000.',
}

SMALL_SCOPE_MAX_ROWS = 100

_SCOPE_FUNNEL = (
    ('input', 'на входе правила'),
    ('after_plant_scope', 'заводы 36*/38*/39*'),
    ('after_basic_scope', 'базовый заводской срез'),
    ('description_matched', 'есть описание'),
    ('after_ru', 'RU отдельным словом в описании'),
    ('after_abp', 'описание без ABP'),
    ('bpp_rows', 'строки BPP'),
)

_SYRUP_SCOPE = (
    'сиропы ZRW с группой 1001004, 1001022 или 1001024, '
    'либо ZSF с упаковкой ZSY и группой 1001009'
)

SCOPE_IN_WORDS = {
    'RPCOMP_15.1': 'ZFG/ZFGS/ZFGC и MEINS PC или CS.',
    'RPCOMP_161.3': 'тип начинается с ZFG.',
    'RPCOMP_166.1': 'описание без ABP.',
    'RPCOMP_196.1': 'описание без ABP.',
    'RPCOMP_253.1': 'тип не ZSTL, описание без ABP.',
    'RPCOMP_293.1': 'ZFG или ZFGS.',
    'RPCOMP_324.1': 'готовая продукция или ZSF с группой 1003012, группа не 1110000.',
    'RPCOMP_325.1': 'готовая продукция.',
    'RPCOMP_371.1': 'готовая продукция, комплекты концентрата, сырьё и полуфабрикат, либо группа 1004010.',
    'RPCOMP_6.1': 'ZSF, ZRW или ZNVL.',
    'RPCOMP_77.1': 'ZSF, ZRW или ZNVL.',
    'RPCONF_15.1': 'ZFG/ZFGS/ZFGC, EAN11 в MARA и MARM заполнены.',
    'RPCONF_161.4': 'SKU ZFG* с группой не 1110000 и найденным BAN на сбытовой 0001 и канале 01.',
    'RPCONF_166.1': 'ZFG/ZFGS, MEINS заполнен.',
    'RPCONF_196.10': 'ZNVL или ZKIT, MTPOS_MARA заполнен.',
    'RPCONF_196.11': 'ZSV, MTPOS_MARA заполнен.',
    'RPCONF_196.12': 'ZSTL, MTPOS_MARA заполнен.',
    'RPCONF_196.13': 'ZSPS, MTPOS_MARA заполнен, есть канал 04.',
    'RPCONF_196.16': 'ZFGC, группа 1111005, бренд ZDY или Z0B, KTGRM F8, MTPOS_MARA заполнен.',
    'RPCONF_253.16': 'группа материалов есть в справочнике описаний.',
    'RPCONF_253.17': 'описание без ABP, MATKL заполнен.',
    'RPCONF_253.4': 'ZFGC, MATKL заполнен.',
    'RPCONF_265.1': 'готовая продукция, MHDRZ заполнен.',
    'RPCONF_293.1': 'ZFG/ZFGS/ZFGC, RMATP заполнен, у материала и эталона есть PAL.',
    'RPCONF_371.1': 'готовая продукция, GEWEI заполнен.',
    'RPCONF_371.5': 'группа есть в справочнике веса, NTGEW заполнен и не отрицательный.',
    'RPCONF_6.2': 'ZNVL, ZSF или ZRW, BRGEW и NTGEW заполнены и не равны 0.',
    'RPCONF_77.1': 'ZSF или ZRW, NTGEW заполнен и не равен 0, вес AUSP найден.',
    'RPCONF_225.4': 'материалы с английским описанием MAKTX.',
    'RPCONF_225.5': 'материалы с английским описанием MAKTX.',
    'RPCOMP_53.1': 'готовая продукция ZFG*. Пустой ATWRT и ZZZZZZZZZZ — ошибка.',
    'RPCONF_53.1': 'готовая продукция ZFG* с кодом BPP в AUSP, без пустого ATWRT и без ZZZZZZZZZZ.',
    'RPCONF_53.2': 'ZFG* с заполненным BPP и пятью атрибутами BPP и MVKE, MTPOS_MARA не ZCVP и не ZSNK.',
    'RPCONF_160.4': 'ZNVM, MTVFP заполнен.',
    'RPCONF_284.1': 'готовая и полуготовая продукция, DISMM заполнен.',
    'RPCONF_284.2': 'ZSPS, DISMM заполнен.',
    'RPCOMP_148.1': 'ZFG/ZFGS/ZFGC/ZNVM, MMSTA не 99, 98 и не 97, описание без ABP.',
    'RPCOMP_284.1': 'перечисленные типы материалов, в описании нет ABP.',
    'RPCOMP_288.1': 'перечисленные типы материалов, в описании нет ABP.',
    'RPCOMP_149.1': 'перечисленные типы, сбытовая не 0001, группа материалов не 1110000.',
    'RPCOMP_153.1': 'ZFG* на сбытовой 0001 и канале 01, иерархия в скоупе правила.',
    'RPCOMP_199.1': 'тип материала не ZCDS.',
    'RPCOMP_252.1': 'ZFG* на сбытовой 0001 и канале 01, иерархия в скоупе правила.',
    'RPCOMP_262.1': 'готовая продукция, а также ZSF/ZNVL с группой 1001009 или 1003012.',
    'RPCOMP_263.1': 'готовая продукция, а также ZSF/ZNVL с группой 1003012.',
    'RPCOMP_264.1': 'готовая продукция.',
    'RPCOMP_290.1': 'готовая продукция, ZRW и ZSF.',
    'RPCOMP_30.1': 'готовая продукция, сиропы и сырьё, для которых бренд обязателен.',
    'RPCOMP_65.1': 'готовая продукция, сиропы и сырьё, для которых вкус обязателен.',
    'RPCOMP_30.2': 'ZMM и группа 1003004.',
    'RPCOMP_30.7': 'ZMM и группа 1003003.',
    'RPCONF_149.8': 'ZSPS, сбытовая не 0001, группа материалов заполнена и не 1110000.',
    'RPCONF_149.9': 'ZRW и ZST, сбытовая не 0001, каналы 01 и 04.',
    'RPCONF_149.10': 'ZRW, сбытовая не 0001, группа материалов заполнена и не 1110000.',
    'RPCONF_149.11': 'ZSF, сбытовая 3600, группа материалов заполнена и не 1110000.',
    'RPCONF_149.12': 'ZSF, сбытовая не 3600, группа материалов заполнена и не 1110000.',
    'RPCONF_199.6': 'ZNVM, MTPOS заполнен.',
    'RPCONF_199.7': 'ZSV, MTPOS заполнен.',
    'RPCONF_199.8': 'ZSTL, MTPOS заполнен.',
    'RPCONF_199.9': 'ZSPS, канал 02 или 04, MTPOS заполнен.',
    'RPCONF_199.10': 'ZFG, ZFGS или ZFGC, MTPOS заполнен.',
    'RPCONF_199.11': 'ZRW или ZSF, MTPOS заполнен.',
    'RPCONF_282.2': 'готовая продукция ZFG*, в английском описании есть (C).',
    'RPCONF_282.3': 'готовая продукция, бренд CIJ и размер упаковки 450, флаг PRAT3.',
    'RPCONF_282.4': 'готовая продукция, бренд CIJ и размер упаковки 450, флаг PRAT2.',
    'RPCONF_282.5': 'готовая продукция в российской базовой иерархии и заданных размерах упаковки.',
    'RPCONF_282.6': 'готовая продукция в российской базовой иерархии и расширенном списке размеров упаковки.',
    'RPCONF_290.1': 'ZSF или ZSFT, PRODH заполнен.',
    'RPCONF_153.2': 'ZFG* на сбытовой 0001 и канале 01, иерархия и размер упаковки в кейсах 749 мл/г.',
    'RPCONF_153.3': 'ZFG* на сбытовой 0001 и канале 01, иерархия и размер упаковки в кейсах 750 мл.',
    'RPCONF_153.4': 'ZFG* на сбытовой 0001 и канале 01, иерархия в кейсах 999 мл/г, кофе или бренда.',
    'RPCONF_252.1': 'ZFG* на сбытовой 0001 и канале 01, строка попала в один из кейсов KONDM.',
    'RPCONF_262.3': f'{_SYRUP_SCOPE}; тип упаковки и PRODH заполнены, пара одна на материал по всем сбытовым.',
    'RPCONF_262.5': 'готовая продукция ZFG*, тип упаковки заполнен, иерархия не в списке исключений.',
    'RPCONF_262.6': 'готовая продукция на сбытовой 0001 и канале 01, у материала заполнен BAN.',
    'RPCONF_263.2': f'{_SYRUP_SCOPE}; размер упаковки и PRODH заполнены, пара одна на материал по всем сбытовым.',
    'RPCONF_263.5': 'готовая продукция на сбытовой 0001 и канале 01, размер есть в GROES или VOLUM.',
    'RPCONF_263.6': 'готовая продукция на сбытовой 0001 и канале 01, у материала заполнен BAN.',
    'RPCONF_264.6': 'готовая продукция на сбытовой 0001 и канале 01, у материала заполнен BAN.',
    'RPCONF_290.3': 'PRODH заполнен и не в списке исключённых иерархий, сбытовая заполнена.',
    'RPCONF_290.4': 'PRODH заполнен, у материала заполнен BAN на той же сбытовой и канале.',
    'RPCONF_30.3': (
        f'{_SYRUP_SCOPE}; строка вне сбытовой 0001, бренд и полный PRODH заполнены, '
        'у материала есть эталон этой пары на 0001.'
    ),
    'RPCONF_30.4': 'готовая продукция на сбытовой 0001 и канале 01, бренд заполнен, у материала заполнен BAN.',
    'RPCONF_30.5': 'готовая продукция вне сбытовой 0001, бренд и уровень L4 иерархии заполнены, эталон есть на 0001.',
    'RPCONF_30.6': 'готовая продукция вне сбытовой 0001 с кодом BPP, бренд заполнен, эталон есть на 0001.',
    'RPCONF_65.2': (
        f'{_SYRUP_SCOPE}; вкус и PRODH заполнены. '
        'В скоуп входят все сбытовые материала, сверки с 0001 нет.'
    ),
    'RPCONF_65.3': 'готовая продукция на сбытовой 0001 и канале 01, вкус заполнен, у материала заполнен BAN.',
}


def _scope_count(value) -> Optional[int]:
    try:
        return int(value)
    except (TypeError, ValueError):
        return None


def format_small_scope_comment(rule_code, stats, skip_reason: str = '') -> str:
    stats = stats or {}
    evaluated = _scope_count(stats.get('evaluated'))
    if evaluated is None or evaluated > SMALL_SCOPE_MAX_ROWS:
        return ''
    steps = []
    for key, label in _SCOPE_FUNNEL:
        count = _scope_count(stats.get(key)) if key in stats else None
        if count is None:
            continue
        steps.append(f"{count:,}".replace(',', ' ') + ' ' + label)
    head = f"В итоговом скоупе {evaluated:,} строк.".replace(',', ' ')
    funnel = f" Воронка: {' → '.join(steps)}." if steps else ''
    why = SCOPE_IN_WORDS.get(str(rule_code or '').strip().upper(), '')
    reason = f' Условие скоупа: {why}' if why else ''
    extras = []
    for key, label in (
        ('skipped_empty_mtvfp', 'пустой MTVFP вне скоупа'),
        ('skipped_empty_dismm', 'пустой DISMM вне скоупа'),
    ):
        count = _scope_count(stats.get(key)) if key in stats else None
        if count:
            extras.append(f"{count:,}".replace(',', ' ') + ' ' + label)
    extra = (' ' + ', '.join(extras) + '.') if extras else ''
    skip = ''
    detail = str(skip_reason or '').strip()
    if evaluated == 0 and detail and detail not in reason:
        skip = ' ' + detail
    return f'{head}{funnel}{reason}{extra}{skip}'.strip()


def find_col(df: pd.DataFrame, names: Sequence[str]) -> Optional[str]:
    if df is None or df.empty:
        return None
    normalized = {
        str(c).strip().upper().replace(' ', '').replace('_', '').replace('.', '').replace('/', '').replace('\\', '').replace('-', ''): c
        for c in df.columns
    }
    for name in names:
        key = str(name).strip().upper().replace(' ', '').replace('_', '').replace('.', '').replace('/', '').replace('\\', '').replace('-', '')
        if key in normalized:
            return normalized[key]
    return None


def _filled(series: pd.Series) -> pd.Series:
    text = series.astype(str).str.strip()
    return series.notna() & text.ne('') & ~text.str.lower().isin({'none', 'null', 'nan', 'na', '<na>', 'nat'})


def _codes(series: pd.Series) -> pd.Series:
    text = series.astype(str).str.strip().str.upper()
    text = text.str.replace(r'\.0+$', '', regex=True)
    return text.where(_filled(series), '')


def _atinn_codes(series: pd.Series) -> pd.Series:
    text = _codes(series)

    def _norm(value: str) -> str:
        if not value:
            return ''
        try:
            return str(int(float(value)))
        except (TypeError, ValueError):
            stripped = value.lstrip('0')
            return stripped or '0'

    return text.map(_norm)


def _matnr(series: pd.Series) -> pd.Series:
    text = _codes(series)
    compact = text.str.replace(r'\s+', '', regex=True)
    numeric = compact.str.fullmatch(r'\d+').fillna(False)
    text = text.where(~numeric, compact)
    return text.str.lstrip('0').replace('', '0')


def _empty_result(reason: str, stats: Optional[dict] = None) -> dict:
    stats = stats or {}
    return {
        'df': pd.DataFrame(),
        'ok_mask': pd.Series(dtype=bool),
        'error_description': '',
        'skip_reason': reason,
        'no_rows_after_filters': bool(stats.get('no_rows_after_filters')),
        'stats': stats,
    }


def _no_rows_after_filters(reason: str, stats: Optional[dict] = None) -> dict:
    stats = dict(stats or {})
    stats['no_rows_after_filters'] = True
    return _empty_result(reason, stats)


def _result(df: pd.DataFrame, ok_mask: pd.Series, rule_code: str, stats: dict) -> dict:
    return {
        'df': df,
        'ok_mask': ok_mask.astype(bool),
        'error_description': ERROR_DESCRIPTIONS.get(rule_code, rule_code),
        'skip_reason': None,
        'stats': stats,
    }


# RU отдельным словом: «COLA RU» и «PRODUCT-RU» входят, RUSSIA и «ru» — нет.
_RU_REGION = re.compile(r'(?<![A-Za-z0-9])RU(?![A-Za-z0-9])')


def description_has_ru_region(series: pd.Series) -> pd.Series:
    text = series.astype(str)
    return series.notna() & text.str.contains(_RU_REGION, na=False)


def _english_makt(makt: pd.DataFrame) -> tuple[pd.DataFrame, Optional[str]]:
    if makt is None or makt.empty:
        return pd.DataFrame(), None
    spras_col = find_col(makt, ('SPRAS', 'LANGU', 'LANGUAGE', 'LANG'))
    # Колонки языка нет — берём весь MAKT, иначе фильтр ABP не к чему применить.
    if not spras_col:
        return makt.copy(), None
    language = _codes(makt[spras_col])
    english = makt.loc[language.eq('E') | language.eq('EN')].copy()
    return english, spras_col


def _attach_material_description(mara: pd.DataFrame, makt: pd.DataFrame) -> tuple[pd.DataFrame, Optional[str]]:
    existing = find_col(mara, ('material_description', 'MAKTX'))
    if existing:
        out = mara.copy()
        out['LOOKUP_MATERIAL_DESCRIPTION'] = out[existing]
        return out, 'LOOKUP_MATERIAL_DESCRIPTION'

    english, _ = _english_makt(makt)
    mara_matnr = find_col(mara, ('MATNR', 'material_code', 'MATERIAL', 'MATERIAL_NUMBER'))
    makt_matnr = find_col(english, ('MATNR', 'material_code', 'MATERIAL', 'MATERIAL_NUMBER'))
    maktx_col = find_col(english, ('MAKTX', 'material_description'))
    if not mara_matnr or not makt_matnr or not maktx_col:
        return mara.copy(), None

    lookup = makt.attrs.get('_dq_material_description_lookup')
    if not isinstance(lookup, dict):
        keys = _matnr(english[makt_matnr])
        values = english[maktx_col]
        valid = keys.ne('0') & _filled(values)
        pairs = pd.DataFrame({'key': keys.loc[valid], 'value': values.loc[valid]})
        lookup = pairs.drop_duplicates('key', keep='first').set_index('key')['value'].to_dict()
        makt.attrs['_dq_material_description_lookup'] = lookup
    out = mara.copy()
    out['LOOKUP_MATERIAL_DESCRIPTION'] = _matnr(out[mara_matnr]).map(lookup)
    return out, 'LOOKUP_MATERIAL_DESCRIPTION'


def _scope_mara_not_abp(mara: pd.DataFrame, makt: pd.DataFrame, rule_code: str) -> tuple[pd.DataFrame, dict, Optional[str]]:
    stats = {'input': len(mara), 'description_matched': 0, 'after_abp': 0, 'evaluated': 0}
    work, desc_col = _attach_material_description(mara, makt)
    if not desc_col:
        return work.iloc[0:0].copy(), stats, f'{rule_code}: MAKT.MAKTX (SPRAS=E) не найден — нельзя применить NOT LIKE %ABP%'
    stats['description_matched'] = int(_filled(work[desc_col]).sum())
    if stats['description_matched'] == 0:
        return work.iloc[0:0].copy(), stats, (
            f'{rule_code}: MARA не сджойнилась с MAKT по MATNR — '
            'проверьте колонки MATNR/MATERIAL_NUMBER и формат ключа'
        )
    non_abp = _filled(work[desc_col]) & ~work[desc_col].astype(str).str.contains('ABP', case=False, na=False)
    work = work.loc[non_abp].copy()
    stats['after_abp'] = len(work)
    return work, stats, None


def _numbers(series: pd.Series) -> pd.Series:
    text = series.astype(str).str.strip().str.replace(',', '.', regex=False)
    return pd.to_numeric(text, errors='coerce')


def _json_file_rows(filename: str) -> list:
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    path = os.path.join(root, 'json files', filename)
    if not os.path.isfile(path):
        return []
    try:
        with open(path, 'r', encoding='utf-8') as handle:
            payload = json.load(handle)
    except Exception:
        return []
    if isinstance(payload, list):
        return payload
    if isinstance(payload, dict):
        rows = payload.get('rows')
        if isinstance(rows, list):
            return rows
    return []


def _mara_loader(mara: pd.DataFrame, makt: pd.DataFrame, loader):
    if loader is not None:
        return loader

    def _local(name):
        key = str(name or '').strip().upper()
        if key == 'MAKT':
            return makt
        if key == 'MARA':
            return mara
        return pd.DataFrame()

    return _local


def _need_col(work: pd.DataFrame, names: Sequence[str], rule_code: str, label: str, stats: dict):
    col = find_col(work, names)
    if not col:
        return None, _empty_result(f'{rule_code}: {label} не найден', stats)
    return col, None


def _finish_mara(scoped: pd.DataFrame, ok: pd.Series, rule_code: str, stats: dict) -> dict:
    stats['evaluated'] = len(scoped)
    if scoped.empty:
        return _no_rows_after_filters(f'{rule_code}: нет строк после условий technical_definition', stats)
    return _result(scoped, ok, rule_code, stats)


def _mvke_sales_rows(loader) -> pd.DataFrame:
    mvke = _load(loader, 'MVKE')
    if mvke is None or mvke.empty:
        return pd.DataFrame()
    matnr_col = find_col(mvke, ('MATNR', 'material_code', 'MATERIAL'))
    vkorg_col = find_col(mvke, ('VKORG', 'sales_org_code'))
    vtweg_col = find_col(mvke, ('VTWEG', 'distribution_channel_code'))
    if not matnr_col or not vkorg_col or not vtweg_col:
        return pd.DataFrame()
    out = mvke.copy()
    out['_DQ_MATNR'] = _matnr(out[matnr_col])
    out['_DQ_VKORG'] = _codes(out[vkorg_col]).str.zfill(4)
    out['_DQ_VTWEG'] = _codes(out[vtweg_col]).str.zfill(2)
    return out


def _bpp_lookup(loader) -> dict:
    from utils.mvke_conformity_rules import _characteristic_lookup
    return _characteristic_lookup(loader, 'CCHBC_BPP_CODE', material_class_only=True)


def _spr_weight_lookup(loader) -> dict:
    atinn = _atinn_from_cabn(_load(loader, 'CABN'), 'SPR_MM_WEIGHT') or _atinn_from_cabn_filter_json('SPR_MM_WEIGHT')
    if not atinn:
        return {}
    frames = []
    for name in ('AUSP', 'AUSP_MATERIAL', 'AUSP 829.861'):
        frame = _load(loader, name)
        if frame is not None and not frame.empty:
            frames.append(frame)
    if not frames:
        return {}
    ausp = pd.concat(frames, ignore_index=True)
    atinn_col = find_col(ausp, ('ATINN',))
    objek_col = find_col(ausp, ('OBJEK', 'MATNR', 'MATERIAL'))
    value_col = find_col(ausp, ('ATFLV', 'ATWRT'))
    if not atinn_col or not objek_col or not value_col:
        return {}
    work = ausp.loc[_atinn_codes(ausp[atinn_col]).isin(atinn)].copy()
    klart_col = find_col(work, ('KLART', 'CLASS_TYPE'))
    if klart_col:
        klart = _codes(work[klart_col])
        work = work.loc[klart.isin({'001', '1', ''}) | work[klart_col].isna()].copy()
    if work.empty:
        return {}
    keys = _matnr(work[objek_col])
    values = _numbers(work[value_col])
    out = {}
    for key, value in zip(keys, values):
        if key and key != '0' and pd.notna(value) and key not in out:
            out[key] = float(value)
    return out


def _marm_rows(loader) -> pd.DataFrame:
    marm = _load(loader, 'MARM')
    if marm is None or marm.empty:
        return pd.DataFrame()
    matnr_col = find_col(marm, ('MATNR', 'material_code', 'MATERIAL'))
    meinh_col = find_col(marm, ('MEINH', 'alternative_unit_of_measure_code', 'MEINS'))
    if not matnr_col or not meinh_col:
        return pd.DataFrame()
    out = marm.copy()
    out['_DQ_MATNR'] = _matnr(out[matnr_col])
    out['_DQ_MEINH'] = _codes(out[meinh_col])
    umrez_col = find_col(out, ('UMREZ', 'conversion_numerator'))
    umren_col = find_col(out, ('UMREN', 'conversion_denominator'))
    factor_col = find_col(out, ('conversion_factor', 'UMREN_UMREZ'))
    if factor_col:
        out['_DQ_FACTOR'] = _numbers(out[factor_col])
    elif umrez_col and umren_col:
        numerator = _numbers(out[umrez_col])
        denominator = _numbers(out[umren_col]).replace(0, pd.NA)
        out['_DQ_FACTOR'] = numerator / denominator
    else:
        out['_DQ_FACTOR'] = pd.NA
    ean_col = find_col(out, ('EAN11', 'ean_code', 'EAN'))
    out['_DQ_EAN'] = _codes(out[ean_col]) if ean_col else ''
    return out


def _weight_grams(net: pd.Series, unit: pd.Series) -> pd.Series:
    grams = net.copy()
    code = _codes(unit)
    grams = grams.where(~code.eq('KG'), net * 1000)
    grams = grams.where(~code.eq('G'), net)
    grams = grams.where(~code.eq('TO'), net * 1000000)
    grams = grams.where(code.isin({'KG', 'G', 'TO'}), pd.NA)
    return grams


def evaluate_mara_rule(
    mara: pd.DataFrame,
    rule_code: str,
    value_col: str,
    makt: pd.DataFrame,
    loader=None,
) -> dict:
    rc = str(rule_code).strip().upper()
    work, stats, skip_reason = _scope_mara_not_abp(mara, makt, rc)
    if skip_reason:
        return _empty_result(skip_reason, stats)

    mtart_col = find_col(work, ('MTART', 'material_type_code'))
    if not mtart_col:
        return _empty_result(f'{rc}: MARA.MTART не найден', stats)
    if not value_col or value_col not in work.columns:
        return _empty_result(f'{rc}: проверяемая колонка не найдена', stats)

    load = _mara_loader(mara, makt, loader)
    mtart = _codes(work[mtart_col])
    matkl_col = find_col(work, ('MATKL', 'material_group_code'))
    matkl = _codes(work[matkl_col]) if matkl_col else pd.Series('', index=work.index)
    matnr_col = find_col(work, ('MATNR', 'material_code', 'MATERIAL'))
    matnr = _matnr(work[matnr_col]) if matnr_col else pd.Series('', index=work.index)

    if rc == 'RPCOMP_15.1':
        meins_col, missing = _need_col(work, ('MEINS', 'base_unit_of_measure_code'), rc, 'MARA.MEINS', stats)
        if missing:
            return missing
        scope = mtart.isin(EAN_SCOPE_TYPES) & _codes(work[meins_col]).isin({'PC', 'CS'})
        scoped = work.loc[scope].copy()
        ok = _filled(scoped[value_col])
        return _finish_mara(scoped, ok, rc, stats)

    if rc == 'RPCOMP_166.1':
        scoped = work.copy()
        ok = _filled(scoped[value_col])
        return _finish_mara(scoped, ok, rc, stats)

    if rc == 'RPCOMP_196.1':
        scoped = work.copy()
        ok = _filled(scoped[value_col])
        return _finish_mara(scoped, ok, rc, stats)

    if rc == 'RPCOMP_253.1':
        scope = ~mtart.eq('ZSTL')
        scoped = work.loc[scope].copy()
        ok = _filled(scoped[value_col])
        return _finish_mara(scoped, ok, rc, stats)

    if rc == 'RPCOMP_293.1':
        scope = mtart.isin({'ZFG', 'ZFGS'})
        scoped = work.loc[scope].copy()
        ok = _filled(scoped[value_col])
        return _finish_mara(scoped, ok, rc, stats)

    if rc == 'RPCOMP_324.1':
        if not matkl_col:
            return _empty_result(f'{rc}: MARA.MATKL не найден', stats)
        scope = ~matkl.eq('1110000') & (
            mtart.isin(FINISHED_GOODS_TYPES) | (mtart.eq('ZSF') & matkl.eq('1003012'))
        )
        scoped = work.loc[scope].copy()
        ok = _filled(scoped[value_col])
        return _finish_mara(scoped, ok, rc, stats)

    if rc == 'RPCOMP_325.1':
        scope = mtart.isin(FINISHED_GOODS_TYPES)
        scoped = work.loc[scope].copy()
        total = _numbers(scoped[value_col])
        ok = total.notna() & total.gt(0)
        return _finish_mara(scoped, ok, rc, stats)

    if rc == 'RPCOMP_371.1':
        if not matkl_col:
            return _empty_result(f'{rc}: MARA.MATKL не найден', stats)
        scope = (
            mtart.isin(FINISHED_GOODS_TYPES | CONCENTRATE_KIT_TYPES | RAW_SEMI_TYPES)
            | matkl.eq('1004010')
        )
        scoped = work.loc[scope].copy()
        ok = _filled(scoped[value_col])
        return _finish_mara(scoped, ok, rc, stats)

    if rc in {'RPCOMP_6.1', 'RPCOMP_77.1'}:
        scope = mtart.isin(WEIGHT_SCOPE_TYPES)
        scoped = work.loc[scope].copy()
        weight = _numbers(scoped[value_col])
        ok = weight.notna() & weight.gt(0)
        return _finish_mara(scoped, ok, rc, stats)

    if rc == 'RPCOMP_161.3':
        return _evaluate_ban_availability(work, stats, rc, load, mtart, matnr)

    if rc == 'RPCONF_15.1':
        return _evaluate_marm_ean_factor(work, stats, rc, load, mtart, matnr, value_col)

    if rc == 'RPCONF_161.4':
        return _evaluate_ban_consistency(work, stats, rc, load, mtart, matkl, matnr)

    if rc == 'RPCONF_166.1':
        scope = mtart.isin({'ZFG', 'ZFGS'}) & _filled(work[value_col])
        scoped = work.loc[scope].copy()
        ok = _codes(scoped[value_col]).isin({'CS', 'PC'})
        return _finish_mara(scoped, ok, rc, stats)

    if rc in MTPOS_ALLOWED:
        allowed_by_type = MTPOS_ALLOWED[rc]
        scope = mtart.isin(set(allowed_by_type)) & _filled(work[value_col])
        scoped = work.loc[scope].copy()
        scoped_mtart = _codes(scoped[mtart_col])
        scoped_value = _codes(scoped[value_col])
        ok = pd.Series(False, index=scoped.index)
        for material_type, allowed in allowed_by_type.items():
            ok |= scoped_mtart.eq(material_type) & scoped_value.isin(allowed)
        return _finish_mara(scoped, ok, rc, stats)

    if rc == 'RPCONF_196.13':
        sales = _mvke_sales_rows(load)
        if sales.empty:
            return _empty_result(f'{rc}: MVKE не загружена', stats)
        channel_04 = set(sales.loc[sales['_DQ_VTWEG'].eq('04'), '_DQ_MATNR'])
        scope = mtart.eq('ZSPS') & _filled(work[value_col]) & matnr.isin(channel_04)
        scoped = work.loc[scope].copy()
        ok = _codes(scoped[value_col]).eq('ZSPS')
        return _finish_mara(scoped, ok, rc, stats)

    if rc == 'RPCONF_196.16':
        if not matkl_col:
            return _empty_result(f'{rc}: MARA.MATKL не найден', stats)
        sales = _mvke_sales_rows(load)
        if sales.empty:
            return _empty_result(f'{rc}: MVKE не загружена', stats)
        brand_col = find_col(sales, ('MVGR1', 'brand_code'))
        ktgrm_col = find_col(sales, ('KTGRM', 'account_assignment_group_code', 'account_assignmnet_group_code'))
        if not brand_col or not ktgrm_col:
            return _empty_result(f'{rc}: MVKE.MVGR1 или MVKE.KTGRM не найден', stats)
        matched = sales.loc[
            _codes(sales[brand_col]).isin({'ZDY', 'Z0B'}) & _codes(sales[ktgrm_col]).eq('F8'),
            '_DQ_MATNR',
        ]
        scope = (
            mtart.eq('ZFGC')
            & matkl.eq('1111005')
            & _filled(work[value_col])
            & matnr.isin(set(matched))
        )
        scoped = work.loc[scope].copy()
        ok = _codes(scoped[value_col]).eq('ZCVI')
        return _finish_mara(scoped, ok, rc, stats)

    if rc == 'RPCONF_253.16':
        return _evaluate_group_description(work, stats, rc, matkl)

    if rc == 'RPCONF_253.17':
        return _evaluate_type_group_mapping(work, stats, rc, mtart, matkl, matkl_col)

    if rc == 'RPCONF_253.4':
        scope = mtart.eq('ZFGC') & _filled(work[value_col])
        scoped = work.loc[scope].copy()
        ok = _codes(scoped[value_col]).eq('1111005')
        return _finish_mara(scoped, ok, rc, stats)

    if rc == 'RPCONF_265.1':
        total_col = find_col(work, ('MHDHB', 'total_shelf_life'))
        if not total_col:
            return _empty_result(f'{rc}: MARA.MHDHB не найден', stats)
        remaining = pd.to_numeric(work[value_col], errors='coerce')
        total = pd.to_numeric(work[total_col], errors='coerce')
        scope = mtart.isin(FINISHED_GOODS_TYPES) & remaining.notna() & total.notna()
        scoped = work.loc[scope].copy()
        ok = pd.to_numeric(scoped[value_col], errors='coerce').le(
            pd.to_numeric(scoped[total_col], errors='coerce')
        )
        return _finish_mara(scoped, ok, rc, stats)

    if rc == 'RPCONF_293.1':
        return _evaluate_pal_reference(work, stats, rc, load, mtart, matnr, value_col)

    if rc == 'RPCONF_371.1':
        scope = mtart.isin(FINISHED_GOODS_TYPES) & _filled(work[value_col])
        scoped = work.loc[scope].copy()
        ok = _codes(scoped[value_col]).eq('KG')
        return _finish_mara(scoped, ok, rc, stats)

    if rc == 'RPCONF_371.5':
        return _evaluate_weight_range(work, stats, rc, matkl, matkl_col, value_col)

    if rc == 'RPCONF_6.2':
        net_col, missing = _need_col(work, ('NTGEW', 'net_weight'), rc, 'MARA.NTGEW', stats)
        if missing:
            return missing
        gross = _numbers(work[value_col])
        net = _numbers(work[net_col])
        scope = (
            mtart.isin({'ZNVL', 'ZSF', 'ZRW'})
            & gross.notna() & gross.ne(0)
            & net.notna() & net.ne(0)
        )
        scoped = work.loc[scope].copy()
        ok = _numbers(scoped[value_col]).ge(_numbers(scoped[net_col]))
        return _finish_mara(scoped, ok, rc, stats)

    if rc == 'RPCONF_77.1':
        return _evaluate_net_vs_spr(work, stats, rc, load, mtart, matnr, value_col)

    return _empty_result(f'{rc}: MARA evaluator отсутствует', stats)


def _first_sales_0001_01(sales: pd.DataFrame) -> pd.DataFrame:
    if sales.empty:
        return sales
    scoped = sales.loc[sales['_DQ_VKORG'].eq('0001') & sales['_DQ_VTWEG'].eq('01')].copy()
    return scoped.drop_duplicates('_DQ_MATNR', keep='first')


def _evaluate_ban_availability(work, stats, rc, loader, mtart, matnr) -> dict:
    scope = mtart.str.startswith('ZFG')
    scoped = work.loc[scope].copy()
    if scoped.empty:
        return _finish_mara(scoped, pd.Series(dtype=bool), rc, stats)
    wrkst_col = find_col(scoped, ('WRKST', 'ban_code'))
    if not wrkst_col:
        return _empty_result(f'{rc}: MARA.WRKST не найден', stats)
    sales = _first_sales_0001_01(_mvke_sales_rows(loader))
    if sales.empty:
        return _empty_result(f'{rc}: нет строк MVKE 0001/01', stats)
    needed = {
        'MVGR1': ('MVGR1', 'brand_code'),
        'MVGR2': ('MVGR2', 'flavour_code'),
        'MVGR3': ('MVGR3', 'pack_type_code'),
        'MVGR4': ('MVGR4', 'pack_size_code'),
        'MVGR5': ('MVGR5', 'sales_unit_code'),
        'PRODH': ('PRODH', 'product_hierarchy_code'),
    }
    cols = {}
    for key, names in needed.items():
        col = find_col(sales, names)
        if not col:
            return _empty_result(f'{rc}: MVKE.{key} не найден', stats)
        cols[key] = col
    bpp = _bpp_lookup(loader)
    sales_by_matnr = sales.set_index('_DQ_MATNR')
    ok_flags = []
    for idx, key in zip(scoped.index, _matnr(scoped[find_col(scoped, ('MATNR', 'material_code', 'MATERIAL'))])):
        ban_ok = _filled(pd.Series([scoped.at[idx, wrkst_col]])).iloc[0]
        bpp_ok = bool(bpp.get(key))
        sales_ok = False
        if key in sales_by_matnr.index:
            row = sales_by_matnr.loc[key]
            sales_ok = all(_filled(pd.Series([row[col]])).iloc[0] for col in cols.values())
        ok_flags.append(bool(ban_ok and bpp_ok and sales_ok))
    return _finish_mara(scoped, pd.Series(ok_flags, index=scoped.index), rc, stats)


def _evaluate_marm_ean_factor(work, stats, rc, loader, mtart, matnr, value_col) -> dict:
    marm = _marm_rows(loader)
    if marm.empty:
        return _empty_result(f'{rc}: MARM не загружена', stats)
    scope = mtart.isin(EAN_SCOPE_TYPES) & _filled(work[value_col])
    scoped = work.loc[scope].copy()
    ok_flags = []
    keep = []
    for idx, key, ean in zip(scoped.index, matnr.loc[scoped.index], _codes(scoped[value_col])):
        rows = marm.loc[marm['_DQ_MATNR'].eq(key) & marm['_DQ_EAN'].ne('')]
        if rows.empty:
            continue
        bad = False
        checked = False
        for _ean, group in rows.groupby('_DQ_EAN'):
            factors = group['_DQ_FACTOR'].dropna().unique()
            if len(factors) == 0:
                continue
            checked = True
            if len(factors) > 1:
                bad = True
        if not checked:
            continue
        keep.append(idx)
        ok_flags.append(not bad)
    scoped = scoped.loc[keep].copy()
    return _finish_mara(scoped, pd.Series(ok_flags, index=scoped.index), rc, stats)


def _evaluate_ban_consistency(work, stats, rc, loader, mtart, matkl, matnr) -> dict:
    wrkst_col = find_col(work, ('WRKST', 'ban_code'))
    if not wrkst_col:
        return _empty_result(f'{rc}: MARA.WRKST не найден', stats)
    sales = _first_sales_0001_01(_mvke_sales_rows(loader))
    if sales.empty:
        return _empty_result(f'{rc}: нет строк MVKE 0001/01', stats)
    field_names = {
        'brand': ('MVGR1', 'brand_code'),
        'flavour': ('MVGR2', 'flavour_code'),
        'pack_type': ('MVGR3', 'pack_type_code'),
        'pack_size': ('MVGR4', 'pack_size_code'),
        'sales_unit': ('MVGR5', 'sales_unit_code'),
        'hierarchy': ('PRODH', 'product_hierarchy_code'),
    }
    cols = {}
    for key, names in field_names.items():
        col = find_col(sales, names)
        if not col:
            return _empty_result(f'{rc}: MVKE.{names[0]} не найден', stats)
        cols[key] = col
    bpp = _bpp_lookup(loader)
    mara_by_matnr = {}
    for key, ban, group, material_type in zip(matnr, _matnr(work[wrkst_col]), matkl, mtart):
        if key and key != '0' and key not in mara_by_matnr:
            mara_by_matnr[key] = {'ban': ban if ban != '0' else '', 'group': group, 'type': material_type}
    sales_by_matnr = sales.set_index('_DQ_MATNR')
    scope = mtart.str.startswith('ZFG') & ~matkl.eq('1110000')
    scoped = work.loc[scope].copy()
    keep = []
    ok_flags = []
    for idx, key in zip(scoped.index, matnr.loc[scoped.index]):
        sku = mara_by_matnr.get(key)
        if not sku or not sku['ban']:
            continue
        ban = mara_by_matnr.get(sku['ban'])
        if not ban or not str(ban['type']).startswith('ZFG') or ban['group'] != '1110000':
            continue
        if key not in sales_by_matnr.index or sku['ban'] not in sales_by_matnr.index:
            continue
        sku_sales = sales_by_matnr.loc[key]
        ban_sales = sales_by_matnr.loc[sku['ban']]
        sku_bpp = bpp.get(key, '')
        ban_bpp = bpp.get(sku['ban'], '')
        values = [
            sku['ban'], ban['ban'], sku_bpp, ban_bpp,
            _codes(pd.Series([sku_sales[cols['brand']]])).iloc[0],
            _codes(pd.Series([ban_sales[cols['brand']]])).iloc[0],
            _codes(pd.Series([sku_sales[cols['flavour']]])).iloc[0],
            _codes(pd.Series([ban_sales[cols['flavour']]])).iloc[0],
            _codes(pd.Series([sku_sales[cols['pack_type']]])).iloc[0],
            _codes(pd.Series([ban_sales[cols['pack_type']]])).iloc[0],
            _codes(pd.Series([sku_sales[cols['pack_size']]])).iloc[0],
            _codes(pd.Series([ban_sales[cols['pack_size']]])).iloc[0],
            _codes(pd.Series([sku_sales[cols['sales_unit']]])).iloc[0],
            _codes(pd.Series([ban_sales[cols['sales_unit']]])).iloc[0],
            _codes(pd.Series([sku_sales[cols['hierarchy']]])).iloc[0],
            _codes(pd.Series([ban_sales[cols['hierarchy']]])).iloc[0],
        ]
        if any(not item for item in values):
            continue
        sku_l4 = values[14][:11]
        same = (
            values[0] == values[1]
            and values[2] == values[3]
            and values[4] == values[5]
            and values[8] == values[9]
            and values[10] == values[11]
            and values[12] == values[13]
            and values[14] == values[15]
        )
        if sku_l4 != '01010022145':
            same = same and values[6] == values[7]
        keep.append(idx)
        ok_flags.append(bool(same))
    scoped = scoped.loc[keep].copy()
    return _finish_mara(scoped, pd.Series(ok_flags, index=scoped.index), rc, stats)


def _conf_description_like(description: str, pattern: str) -> bool:
    text = str(pattern or '').strip().upper()
    value = str(description or '').strip().upper()
    if not text or not value:
        return False
    if text.endswith('%'):
        return value.startswith(text[:-1])
    return value == text or value.startswith(text)


def _weight_row_matches_units(row, meins: str, unit: str) -> bool:
    row_meins = str(row.get('base_unit_of_measure_code') or '').strip().upper()
    row_unit = str(row.get('weight_unit') or '').strip().upper()
    if row_meins and meins and row_meins != meins:
        return False
    if row_unit and unit and row_unit != unit:
        return False
    return True


def _evaluate_group_description(work, stats, rc, matkl) -> dict:
    rows = _json_file_rows('conf_material_group_description.json')
    if not rows:
        return _empty_result(f'{rc}: нет файла json files/conf_material_group_description.json', stats)
    desc_col = find_col(work, ('LOOKUP_MATERIAL_DESCRIPTION', 'MAKTX', 'material_description'))
    if not desc_col:
        return _empty_result(f'{rc}: описание материала не найдено', stats)
    by_group = {}
    for row in rows:
        group = str(row.get('material_group_code') or '').strip()
        text = str(row.get('material_description') or '').strip()
        if group and text:
            by_group.setdefault(group, []).append(text)
    scope = matkl.isin(set(by_group)) & _filled(work[desc_col])
    scoped = work.loc[scope].copy()
    ok_flags = []
    for group, description in zip(matkl.loc[scoped.index], scoped[desc_col].astype(str)):
        prefix = description[:15]
        hit = False
        for pattern in by_group.get(group, []):
            if pattern.endswith('%'):
                hit = prefix.startswith(pattern[:-1]) or description.startswith(pattern[:-1])
            else:
                hit = prefix == pattern[:15] or description.startswith(pattern)
            if hit:
                break
        ok_flags.append(hit)
    return _finish_mara(scoped, pd.Series(ok_flags, index=scoped.index), rc, stats)


def _evaluate_type_group_mapping(work, stats, rc, mtart, matkl, matkl_col) -> dict:
    if not matkl_col:
        return _empty_result(f'{rc}: MARA.MATKL не найден', stats)
    rows = _json_file_rows('material_type_group_mapping.json')
    if not rows:
        return _empty_result(f'{rc}: нет json files/material_type_group_mapping.json', stats)
    allowed = {
        (str(row.get('material_type_code') or '').strip().upper(), str(row.get('material_group_code') or '').strip())
        for row in rows
    }
    scope = _filled(work[matkl_col])
    scoped = work.loc[scope].copy()
    ok = pd.Series(
        [(material_type, group) in allowed for material_type, group in zip(mtart.loc[scoped.index], matkl.loc[scoped.index])],
        index=scoped.index,
    )
    return _finish_mara(scoped, ok, rc, stats)


def _evaluate_pal_reference(work, stats, rc, loader, mtart, matnr, value_col) -> dict:
    marm = _marm_rows(loader)
    if marm.empty:
        return _empty_result(f'{rc}: MARM не загружена', stats)
    pal = marm.loc[marm['_DQ_MEINH'].eq('PAL') & marm['_DQ_FACTOR'].notna()]
    pal_factor = pal.drop_duplicates('_DQ_MATNR', keep='first').set_index('_DQ_MATNR')['_DQ_FACTOR'].to_dict()
    scope = mtart.isin(EAN_SCOPE_TYPES) & _filled(work[value_col])
    scoped = work.loc[scope].copy()
    keep = []
    ok_flags = []
    refs = _matnr(scoped[value_col])
    for idx, key, ref in zip(scoped.index, matnr.loc[scoped.index], refs):
        own = pal_factor.get(key)
        other = pal_factor.get(ref)
        if own is None or other is None or pd.isna(own) or pd.isna(other):
            continue
        keep.append(idx)
        ok_flags.append(float(own) == float(other))
    scoped = scoped.loc[keep].copy()
    return _finish_mara(scoped, pd.Series(ok_flags, index=scoped.index), rc, stats)


def _evaluate_weight_range(work, stats, rc, matkl, matkl_col, value_col) -> dict:
    rows = _json_file_rows('conf_material_group_weight.json')
    if not rows:
        return _empty_result(f'{rc}: нет файла json files/conf_material_group_weight.json', stats)
    if not matkl_col:
        return _empty_result(f'{rc}: MARA.MATKL не найден', stats)
    unit_col = find_col(work, ('GEWEI', 'weight_unit'))
    meins_col = find_col(work, ('MEINS', 'base_unit_of_measure_code'))
    desc_col = find_col(work, ('LOOKUP_MATERIAL_DESCRIPTION', 'MAKTX', 'material_description'))
    net = _numbers(work[value_col])
    groups = {str(row.get('material_group_code') or '').strip() for row in rows}
    scope = matkl.isin(groups) & net.notna() & net.ge(0) & _filled(work[desc_col] if desc_col else work[value_col])
    if desc_col:
        scope = scope & ~work[desc_col].astype(str).str.contains('ABP', case=False, na=False)
    scoped = work.loc[scope].copy()
    ok_flags = []
    for idx in scoped.index:
        group = matkl.loc[idx]
        unit = _codes(pd.Series([scoped.at[idx, unit_col]])).iloc[0] if unit_col else ''
        meins = _codes(pd.Series([scoped.at[idx, meins_col]])).iloc[0] if meins_col else ''
        description = str(scoped.at[idx, desc_col]) if desc_col else ''
        weight = float(net.loc[idx])
        if not unit:
            ok_flags.append(False)
            continue
        candidates = [row for row in rows if str(row.get('material_group_code') or '').strip() == group]
        specific = [
            row for row in candidates
            if str(row.get('material_description') or '').strip()
            and _conf_description_like(description, row.get('material_description'))
            and _weight_row_matches_units(row, meins, unit)
        ]
        generic = [
            row for row in candidates
            if not str(row.get('material_description') or '').strip()
            and _weight_row_matches_units(row, meins, unit)
        ]
        chosen = specific or generic
        if not chosen:
            ok_flags.append(False)
            continue
        row = chosen[0]
        low = pd.to_numeric(row.get('min_weight'), errors='coerce')
        high = pd.to_numeric(row.get('max_weight'), errors='coerce')
        ok_flags.append(pd.notna(low) and pd.notna(high) and low <= weight <= high)
    return _finish_mara(scoped, pd.Series(ok_flags, index=scoped.index), rc, stats)


def _evaluate_net_vs_spr(work, stats, rc, loader, mtart, matnr, value_col) -> dict:
    unit_col = find_col(work, ('GEWEI', 'weight_unit'))
    if not unit_col:
        return _empty_result(f'{rc}: MARA.GEWEI не найден', stats)
    spr = _spr_weight_lookup(loader)
    if not spr:
        return _empty_result(f'{rc}: AUSP SPR_MM_WEIGHT не найден', stats)
    net = _numbers(work[value_col])
    grams = _weight_grams(net, work[unit_col])
    scope = mtart.isin({'ZSF', 'ZRW'}) & net.notna() & net.ne(0) & grams.notna() & matnr.map(lambda key: key in spr)
    scoped = work.loc[scope].copy()
    ok = grams.loc[scoped.index].round(3).eq(pd.Series(matnr.loc[scoped.index].map(spr), index=scoped.index).round(3))
    return _finish_mara(scoped, ok, rc, stats)


def evaluate_makt_rule(makt: pd.DataFrame, rule_code: str, value_col: str) -> dict:
    rc = str(rule_code).strip().upper()
    stats = {'input': len(makt) if makt is not None else 0, 'evaluated': 0}
    if makt is None or makt.empty:
        return _empty_result(f'{rc}: MAKT пуст', stats)
    if not value_col or value_col not in makt.columns:
        value_col = find_col(makt, ('MAKTX', 'material_description')) or value_col
    if not value_col or value_col not in makt.columns:
        return _empty_result(f'{rc}: MAKT.MAKTX не найден', stats)

    scoped = makt.loc[_filled(makt[value_col])].copy()
    stats['evaluated'] = len(scoped)
    if scoped.empty:
        return _empty_result(f'{rc}: нет заполненных MAKT.MAKTX', stats)
    text = scoped[value_col].astype(str)
    if rc == 'RPCONF_225.4':
        ok = text.eq(text.str.upper())
    elif rc == 'RPCONF_225.5':
        ok = ~text.str.contains(r'^\s|\s$|\s{2,}', regex=True, na=False)
    else:
        return _empty_result(f'{rc}: MAKT evaluator отсутствует', stats)
    return _result(scoped, ok, rc, stats)


def _load(loader: Callable[[str], pd.DataFrame], table_name: str) -> pd.DataFrame:
    try:
        value = loader(table_name)
        return value if value is not None else pd.DataFrame()
    except Exception:
        return pd.DataFrame()


def _dedupe_bpp_ausp(ausp: pd.DataFrame, atinn_col: str, objek_col: str) -> pd.DataFrame:
    work = ausp.copy()
    atzhl_col = find_col(work, ('ATZHL',))
    cluster_col = find_col(work, ('SAP_CLUSTER', 'CLUSTER'))
    klart_col = find_col(work, ('KLART', 'CLASS_TYPE'))
    keys = [atinn_col, objek_col]
    if cluster_col:
        keys.append(cluster_col)
    if klart_col:
        keys.append(klart_col)
    if atzhl_col:
        work['_DQ_ATZHL'] = pd.to_numeric(work[atzhl_col], errors='coerce').fillna(-1)
        work = work.sort_values('_DQ_ATZHL').drop_duplicates(keys, keep='last')
        return work.drop(columns=['_DQ_ATZHL'])
    return work.drop_duplicates(keys, keep='last')


def _material_type_lookup(mara: pd.DataFrame) -> tuple[dict, dict, bool]:
    matnr_col = find_col(mara, ('MATNR', 'material_code', 'MATERIAL'))
    mtart_col = find_col(mara, ('MTART', 'material_type_code'))
    cluster_col = find_col(mara, ('SAP_CLUSTER', 'CLUSTER'))
    if not matnr_col or not mtart_col:
        return {}, {}, False
    exact = {}
    simple = {}
    for idx in mara.index:
        matnr = _matnr(pd.Series([mara.at[idx, matnr_col]])).iloc[0]
        mtart = _codes(pd.Series([mara.at[idx, mtart_col]])).iloc[0]
        cluster = _codes(pd.Series([mara.at[idx, cluster_col]])).iloc[0] if cluster_col else ''
        if matnr and mtart:
            simple.setdefault(matnr, mtart)
            if cluster:
                exact.setdefault((cluster, matnr), mtart)
    return exact, simple, bool(cluster_col)


def _bpp_key_forms(code: str) -> set[str]:
    if not code:
        return set()
    forms = {code}
    if code.isdigit():
        forms.add(code.lstrip('0') or '0')
    return forms


def _expand_bpp_codes(codes: set[str]) -> set[str]:
    out = set()
    for code in codes:
        out |= _bpp_key_forms(code)
    return out


def _bpp_code_matches(code: str, valid_codes: set[str]) -> bool:
    return bool(_bpp_key_forms(code) & valid_codes)


def _atwrt_codes(frame: pd.DataFrame, code_col: str) -> set[str]:
    if frame is None or frame.empty or not code_col:
        return set()
    return set(_codes(frame[code_col])) - {''}


def _bpp_reference_codes(reference: pd.DataFrame) -> set[str]:
    if reference is None or reference.empty:
        return set()
    code_col = find_col(reference, ('ATWRT', 'BPP_CODE'))
    if not code_col:
        return set()
    all_codes = _atwrt_codes(reference, code_col)
    name_col = find_col(reference, ('ATWTB', 'BPP_NAME'))
    if not name_col:
        return all_codes
    named = _atwrt_codes(reference.loc[_filled(reference[name_col])], code_col)
    return named or all_codes


def _bpp_codes_from_cawn(cawn: pd.DataFrame, atinn_needed) -> set[str]:
    if cawn is None or cawn.empty:
        return set()
    code_col = find_col(cawn, ('ATWRT', 'BPP_CODE'))
    if not code_col:
        return set()
    all_codes = _atwrt_codes(cawn, code_col)
    atinn_col = find_col(cawn, ('ATINN',))
    if not atinn_col or not atinn_needed:
        return all_codes
    scoped = cawn.loc[_atinn_codes(cawn[atinn_col]).isin(atinn_needed)]
    return _atwrt_codes(scoped, code_col) or all_codes


def _bpp_codes_from_cawn_pair(cawn: pd.DataFrame, cawnt: pd.DataFrame, atinn_needed) -> tuple[set[str], str]:
    cawn_codes = _bpp_codes_from_cawn(cawn, atinn_needed)
    if cawnt is None or cawnt.empty:
        if cawn_codes:
            return cawn_codes, 'CAWN_M'
        return set(), ''
    atwrt_col = find_col(cawn, ('ATWRT', 'BPP_CODE', 'CODE', 'VALUE')) if cawn is not None and not cawn.empty else None
    atinn_c = find_col(cawn, ('ATINN',)) if cawn is not None and not cawn.empty else None
    atzhl_c = find_col(cawn, ('ATZHL',)) if cawn is not None and not cawn.empty else None
    atinn_t = find_col(cawnt, ('ATINN',))
    atzhl_t = find_col(cawnt, ('ATZHL',))
    atwtb = find_col(cawnt, ('ATWTB', 'ATWRT', 'BPP_CODE'))
    if atwrt_col and atinn_c and atzhl_c and atinn_t and atzhl_t and atwtb:
        work = cawn
        if atinn_needed:
            work = work.loc[_atinn_codes(work[atinn_c]).isin(atinn_needed)]
        texts = cawnt.loc[_filled(cawnt[atwtb])]
        named = set(zip(_atinn_codes(texts[atinn_t]).tolist(), _atinn_codes(texts[atzhl_t]).tolist()))
        if named and not work.empty:
            keys = list(zip(_atinn_codes(work[atinn_c]).tolist(), _atinn_codes(work[atzhl_c]).tolist()))
            mask = pd.Series([(k in named) for k in keys], index=work.index)
            joined = set(_codes(work.loc[mask, atwrt_col])) - {''}
            if joined:
                return joined, 'CAWN_M+CAWNT_M'
    t_codes = _bpp_codes_from_cawn(cawnt, atinn_needed)
    if cawn_codes and t_codes:
        both = cawn_codes & t_codes
        if both:
            return both, 'CAWN_M+CAWNT_M'
    if cawn_codes:
        return cawn_codes, 'CAWN_M'
    if t_codes:
        return t_codes, 'CAWNT_M'
    return set(), ''


def _frame_atwrt(frame: pd.DataFrame) -> set[str]:
    if frame is None or getattr(frame, 'empty', True):
        return set()
    code_col = find_col(frame, ('ATWRT', 'BPP_CODE'))
    if not code_col:
        return set()
    return _atwrt_codes(frame, code_col)


def _resolve_bpp_reference(
    loader: Callable[[str], pd.DataFrame],
    atinn_needed,
) -> tuple[set[str], str]:
    del atinn_needed
    # Справочник BPP — только CAWN_M и CAWNT_M. Обычные CAWN/CAWNT сюда не подставляются.
    found: list[tuple[str, set[str]]] = []
    for name in ('CAWN_M', 'CAWNT_M'):
        codes = _frame_atwrt(_load(loader, name))
        if codes:
            found.append((name, codes))
    if not found:
        return set(), ''
    codes = set()
    for _source, part in found:
        codes |= part
    return _expand_bpp_codes(codes), '+'.join(source for source, _part in found)


def _cabn_filter_json_path() -> str:
    return os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'json files', 'ausp_cabn_filter.json'))


def _atinn_from_cabn(cabn: pd.DataFrame, atnam: str) -> set[str]:
    if cabn is None or cabn.empty:
        return set()
    atnam_col = find_col(cabn, ('ATNAM', 'CHARACT', 'CHARACTERISTIC', 'ATNAME'))
    atinn_col = find_col(cabn, ('ATINN',))
    if not atnam_col or not atinn_col:
        return set()
    names = _codes(cabn[atnam_col])
    matched = cabn.loc[names.eq(str(atnam).strip().upper()), atinn_col]
    return set(_atinn_codes(matched)) - {''}


def _atinn_from_cabn_filter_json(atnam: str) -> set[str]:
    path = _cabn_filter_json_path()
    if not os.path.isfile(path):
        return set()
    try:
        with open(path, 'r', encoding='utf-8') as f:
            data = json.load(f)
    except (OSError, ValueError, TypeError):
        return set()
    rows = data.get('rows', data if isinstance(data, list) else [])
    target = str(atnam).strip().upper()
    out = set()
    for row in rows:
        if not isinstance(row, dict):
            continue
        if str(row.get('ATNAM') or '').strip().upper() != target:
            continue
        for key in ('ATINN_CL1', 'ATINN_CL2', 'ATINN'):
            raw = row.get(key)
            if raw is None or str(raw).strip() == '':
                continue
            try:
                out.add(str(int(float(str(raw).strip()))))
            except (TypeError, ValueError):
                text = str(raw).strip().lstrip('0')
                if text:
                    out.add(text)
    return out


def resolve_bpp_atinn_codes(loader: Callable[[str], pd.DataFrame]) -> tuple[frozenset[str], str]:
    from_cabn = _atinn_from_cabn(_load(loader, 'CABN'), BPP_ATNAM)
    if from_cabn:
        return frozenset(from_cabn), 'CABN.ATNAM=CCHBC_BPP_CODE'
    from_json = _atinn_from_cabn_filter_json(BPP_ATNAM)
    if from_json:
        return frozenset(from_json), 'ausp_cabn_filter.json CCHBC_BPP_CODE'
    return frozenset(BPP_ATINN_CODES), 'fallback ATINN 829/868'


def is_material_bpp_ausp_table(name: str) -> bool:
    return str(name or '').strip().upper() == MATERIAL_BPP_AUSP_TABLE.upper()


def _is_material_ausp_table_name(name: str) -> bool:
    u = str(name or '').strip().upper()
    return u == 'AUSP' or u.startswith('AUSP_') or is_material_bpp_ausp_table(u)


# Срез по MATNR из MARC. AUSP в список не входит: классификация не режется списком заводов.
MATERIAL_MARC_MATNR_TABLES = frozenset({'MARA', 'MAKT', 'MARC', 'MVKE'})


def material_table_uses_marc_matnr_scope(table_name: str) -> bool:
    u = str(table_name or '').strip().upper()
    return u in MATERIAL_MARC_MATNR_TABLES


def marc_matnr_key_set(marc: pd.DataFrame) -> set[str]:
    if marc is None or marc.empty:
        return set()
    col = find_col(marc, ('MATNR', 'material_code', 'MATERIAL', 'MATERIAL_NUMBER'))
    if not col:
        return set()
    return {key for key in _matnr(marc[col]).tolist() if key and key != '0'}


def filter_frame_to_marc_matnrs(df: pd.DataFrame, table_name: str, allowed: set[str]):
    """Keep rows whose material number is in MARC.MATNR."""
    empty = df.iloc[0:0].copy() if df is not None else pd.DataFrame()
    if not material_table_uses_marc_matnr_scope(table_name):
        return df, None, None
    if df is None or df.empty:
        return empty, None, None
    names = ('MATNR', 'material_code', 'MATERIAL', 'MATERIAL_NUMBER')
    col = None
    for name in names:
        col = find_col(df, (name,))
        if col:
            break
    if not col:
        return empty, None, 'колонка MATNR не найдена'
    if not allowed:
        return empty, col, 'MARC.MATNR пуст'
    keys = _matnr(df[col])
    return df.loc[keys.isin(allowed)].copy(), col, None


def _sample_atinn_text(df: pd.DataFrame) -> str:
    atinn_col = find_col(df, ('ATINN',))
    if not atinn_col:
        return 'нет ATINN'
    present = {v for v in set(_atinn_codes(df[atinn_col])) if v}
    return _format_atinn_list(present) or 'пусто'


def _klart_is_material_class(series: pd.Series) -> pd.Series:
    codes = _codes(series)
    return codes.eq('001') | codes.eq('01') | codes.eq('1')


def _pick_material_ausp_frame(
    ausp: pd.DataFrame,
    table_name: str,
    loader: Callable[[str], pd.DataFrame],
    atinn_needed,
) -> tuple[pd.DataFrame, str, list[tuple[str, str]]]:
    requested = str(table_name or '').strip().upper() or MATERIAL_BPP_AUSP_TABLE
    if is_material_bpp_ausp_table(requested) and ausp is not None and not getattr(ausp, 'empty', True):
        return ausp, MATERIAL_BPP_AUSP_TABLE, [(MATERIAL_BPP_AUSP_TABLE, _sample_atinn_text(ausp))]
    pinned = _load(loader, MATERIAL_BPP_AUSP_TABLE)
    if pinned is not None and not getattr(pinned, 'empty', True):
        return pinned, MATERIAL_BPP_AUSP_TABLE, [(MATERIAL_BPP_AUSP_TABLE, _sample_atinn_text(pinned))]
    return pd.DataFrame(), MATERIAL_BPP_AUSP_TABLE, [(MATERIAL_BPP_AUSP_TABLE, 'нет строк')]


def _bpp_code_by_material(work: pd.DataFrame) -> dict:
    if work is None or work.empty:
        return {}
    objek_col = find_col(work, ('OBJEK', 'MATNR', 'MATERIAL'))
    value_col = find_col(work, ('ATWRT',))
    if not objek_col or not value_col:
        return {}
    keys = work['_DQ_MATNR'] if '_DQ_MATNR' in work.columns else _matnr(work[objek_col])
    out = {}
    for key, value in zip(keys, _codes(work[value_col])):
        if key and key != '0' and key not in out:
            out[key] = value
    return out


def _code_lookup(frame: pd.DataFrame, key_names: Sequence[str], value_names: Sequence[str]) -> dict:
    if frame is None or frame.empty:
        return {}
    key_col = find_col(frame, key_names)
    value_col = find_col(frame, value_names)
    if not key_col or not value_col:
        return {}
    out = {}
    for key, value in zip(_codes(frame[key_col]), _codes(frame[value_col])):
        if key and value and key not in out:
            out[key] = value
    return out


def _bpp_side(code: str, side: str) -> str:
    text = str(code or '').strip().upper()
    if len(text) < 4:
        return ''
    return text[:4] if side == 'left' else text[-4:]


def _evaluate_bpp_completeness(bpp_rows: pd.DataFrame, loader, stats: dict, rc: str) -> dict:
    mara = _load(loader, 'MARA')
    matnr_col = find_col(mara, ('MATNR', 'material_code', 'MATERIAL'))
    mtart_col = find_col(mara, ('MTART', 'material_type_code'))
    if mara is None or mara.empty or not matnr_col or not mtart_col:
        return _empty_result(f'{rc}: MARA.MATNR/MTART не найдены', stats)
    types = _codes(mara[mtart_col])
    scoped = mara.loc[types.str.startswith('ZFG')].copy()
    allowed = _empty_mara_mmsta_keys(mara)
    if allowed is not None:
        scoped = scoped.loc[_matnr(scoped[matnr_col]).isin(allowed)].copy()
    if scoped.empty:
        return _no_rows_after_filters(f'{rc}: нет материалов MTART LIKE ZFG% с пустым MARA.MMSTA', stats)
    codes = _bpp_code_by_material(bpp_rows)
    keys = _matnr(scoped[matnr_col])
    atwrt = keys.map(lambda key: codes.get(key, ''))
    scoped['ATWRT'] = list(atwrt)
    scoped['LOOKUP_MATERIAL_TYPE'] = list(_codes(scoped[mtart_col]))
    ok = atwrt.ne('') & atwrt.ne('ZZZZZZZZZZ')
    stats['evaluated'] = len(scoped)
    stats['bpp_rows'] = 0 if bpp_rows is None else len(bpp_rows)
    return _result(scoped, ok, rc, stats)


def _evaluate_bpp_mvgr_match(bpp_rows: pd.DataFrame, loader, stats: dict, rc: str) -> dict:
    if bpp_rows is None or bpp_rows.empty:
        return _empty_result(f'{rc}: нет CCHBC_BPP_CODE в AUSP 829.861', stats)
    bp = _load(loader, 'ZMDM_BP_CODE')
    pack = _load(loader, 'ZMDM_PACK_CODE')
    mvke = _load(loader, 'MVKE')
    mara = _load(loader, 'MARA')
    if bp is None or bp.empty or pack is None or pack.empty:
        return _empty_result(f'{rc}: нет ZMDM_BP_CODE или ZMDM_PACK_CODE', stats)
    if mvke is None or mvke.empty:
        return _empty_result(f'{rc}: MVKE не загружена', stats)
    brand_by_bp = _code_lookup(bp, ('ATWRT4', 'ATWRT', 'BP_CODE'), ('MVGR1', 'mvgr1', 'bpp_brand_code'))
    flavour_by_bp = _code_lookup(bp, ('ATWRT4', 'ATWRT', 'BP_CODE'), ('MVGR2', 'mvgr2', 'bpp_flavour_code'))
    pack_type_by_code = _code_lookup(pack, ('PACKAGE_CODE', 'PACK_CODE', 'ATWRT'), ('pack_type', 'PACK_TYPE', 'MVGR3'))
    pack_size_by_code = _code_lookup(pack, ('PACKAGE_CODE', 'PACK_CODE', 'ATWRT'), ('pack_size', 'PACK_SIZE', 'MVGR4'))
    sales_unit_by_code = _code_lookup(pack, ('PACKAGE_CODE', 'PACK_CODE', 'ATWRT'), ('sales_unit', 'SALES_UNIT', 'MVGR5'))
    if not brand_by_bp or not pack_type_by_code:
        return _empty_result(f'{rc}: в ZMDM_BP_CODE или ZMDM_PACK_CODE нет колонок BPP-атрибутов', stats)
    mvke_matnr = find_col(mvke, ('MATNR', 'material_code', 'MATERIAL'))
    brand_col = find_col(mvke, ('MVGR1', 'brand_code'))
    flavour_col = find_col(mvke, ('MVGR2', 'flavour_code'))
    pack_col = find_col(mvke, ('MVGR3', 'pack_type_code'))
    size_col = find_col(mvke, ('MVGR4', 'pack_size_code'))
    unit_col = find_col(mvke, ('MVGR5', 'sales_unit_code'))
    if not mvke_matnr or not brand_col or not flavour_col or not pack_col or not size_col or not unit_col:
        return _empty_result(f'{rc}: MVKE.MATNR или MVGR1-5 не найдены', stats)
    _exact, simple_type, _has_cluster = _material_type_lookup(mara)
    if not simple_type:
        return _empty_result(f'{rc}: MARA.MATNR/MTART не найдены', stats)
    mtpos_lookup = {}
    mtpos_col = find_col(mara, ('MTPOS_MARA', 'general_item_category_group_code', 'MTPOS'))
    mara_matnr = find_col(mara, ('MATNR', 'material_code', 'MATERIAL'))
    if mtpos_col and mara_matnr:
        for key, value in zip(_matnr(mara[mara_matnr]), _codes(mara[mtpos_col])):
            if key and key != '0' and key not in mtpos_lookup:
                mtpos_lookup[key] = value
    codes = _bpp_code_by_material(bpp_rows)
    work = mvke.copy()
    work['_DQ_MATNR'] = _matnr(work[mvke_matnr])
    work['LOOKUP_MATERIAL_TYPE'] = work['_DQ_MATNR'].map(simple_type).fillna('')
    work['ATWRT'] = work['_DQ_MATNR'].map(lambda key: codes.get(key, ''))
    keep = []
    ok_flags = []
    for idx in work.index:
        material_type = str(work.at[idx, 'LOOKUP_MATERIAL_TYPE'] or '')
        code = str(work.at[idx, 'ATWRT'] or '')
        if not material_type.startswith('ZFG') or not code:
            continue
        if mtpos_lookup.get(work.at[idx, '_DQ_MATNR'], '') in BPP_MVGR_SKIP_MTPOS:
            continue
        bp_key = _bpp_side(code, 'left')
        pack_key = _bpp_side(code, 'right')
        expected = (
            brand_by_bp.get(bp_key, ''),
            flavour_by_bp.get(bp_key, ''),
            pack_type_by_code.get(pack_key, ''),
            pack_size_by_code.get(pack_key, ''),
            sales_unit_by_code.get(pack_key, ''),
        )
        actual = tuple(
            _codes(pd.Series([work.at[idx, col]])).iloc[0]
            for col in (brand_col, flavour_col, pack_col, size_col, unit_col)
        )
        if any(not part for part in expected) or any(not part for part in actual):
            continue
        keep.append(idx)
        ok_flags.append(expected == actual)
    scoped = work.loc[keep].copy()
    if scoped.empty:
        return _no_rows_after_filters(
            f'{rc}: нет строк ZFG* с заполненным BPP и MVGR1-5 вне MTPOS ZCVP/ZSNK',
            stats,
        )
    stats['evaluated'] = len(scoped)
    return _result(scoped, pd.Series(ok_flags, index=scoped.index), rc, stats)


def evaluate_ausp_bpp_rule(
    ausp: pd.DataFrame,
    rule_code: str,
    value_col: str,
    loader: Callable[[str], pd.DataFrame],
    table_name: str = MATERIAL_BPP_AUSP_TABLE,
) -> dict:
    rc = str(rule_code).strip().upper()
    atinn_needed, atinn_source = resolve_bpp_atinn_codes(loader)
    ausp, ausp_table, table_samples = _pick_material_ausp_frame(ausp, table_name, loader, atinn_needed)
    stats = {
        'input': len(ausp) if ausp is not None else 0,
        'bpp_rows': 0,
        'evaluated': 0,
        'reference': '',
        'bpp_atinn': _format_atinn_list(atinn_needed),
        'bpp_atinn_source': atinn_source,
        'ausp_table': ausp_table,
    }
    atinn_col = find_col(ausp, ('ATINN',))
    objek_col = find_col(ausp, ('OBJEK', 'MATNR', 'MATERIAL'))
    if value_col not in (ausp.columns if ausp is not None else []):
        value_col = find_col(ausp, ('ATWRT', value_col or 'ATWRT')) or value_col
    if ausp is None or ausp.empty or not atinn_col or not objek_col or not value_col or value_col not in ausp.columns:
        if rc == 'RPCOMP_53.1':
            return _evaluate_bpp_completeness(pd.DataFrame(), loader, stats, rc)
        if ausp is None or ausp.empty:
            return _empty_result(f'{rc}: таблица {ausp_table} пуста (нужен CCHBC_BPP_CODE в {ausp_table}, KLART=001)', stats)
        return _empty_result(f'{rc}: {ausp_table}.ATINN/OBJEK/ATWRT не найдены', stats)

    atinn = _atinn_codes(ausp[atinn_col])
    present = [v for v in set(atinn) if v]
    present_ordered = _format_atinn_list(present).split(',') if present else []
    stats['ausp_atinn_sample'] = ','.join([p for p in present_ordered if p][:20])
    work = ausp.loc[atinn.isin(atinn_needed)].copy()
    klart_col = find_col(work, ('KLART', 'CLASS_TYPE'))
    if klart_col:
        work = work.loc[_klart_is_material_class(work[klart_col])].copy()
    if not work.empty:
        work = _dedupe_bpp_ausp(work, atinn_col, objek_col)
    stats['bpp_rows'] = len(work)
    if rc == 'RPCOMP_53.1':
        return _evaluate_bpp_completeness(work, loader, stats, rc)
    if work.empty:
        present_s = stats['ausp_atinn_sample'] or 'пусто'
        extra = ''
        present_set = set(present)
        if present_set and present_set <= EQUIPMENT_ATINN_CODES:
            extra = (
                ' Это cooler AUSP_EQUIPMENT (ATINN 24/27/30/52), не BPP материала. '
                'CCHBC_BPP_CODE — CABN.ATNAM → ATINN (обычно 829/868), ATWRT, KLART=001. '
                'Нужен дамп классификации материалов в AUSP (не customer 143/148/151/601 и не cooler).'
            )
        elif present_set and present_set <= CUSTOMER_ATINN_CODES:
            extra = (
                ' Это customer AUSP (143/148/151/601), не BPP. '
                'RPCONF_53.1 читает AUSP классификации: ATWRT по ATINN из CABN.ATNAM=CCHBC_BPP_CODE.'
            )
        other = [f'{name} ATINN={sample}' for name, sample in table_samples if name != ausp_table]
        if other:
            extra += ' Проверены также: ' + '; '.join(other) + '.'
        return _empty_result(
            f'{rc}: нет {BPP_ATNAM} в {ausp_table} (ATINN {{{stats["bpp_atinn"]}}} из {atinn_source}, KLART=001). '
            f'В таблице ATINN: {present_s}.{extra}',
            stats,
        )

    mara = _load(loader, 'MARA')
    if mara.empty:
        return _empty_result(f'{rc}: MARA не найдена для определения MTART', stats)
    exact_type, simple_type, mara_has_cluster = _material_type_lookup(mara)
    if not simple_type:
        return _empty_result(f'{rc}: MARA.MATNR/MTART не найдены', stats)

    work = work.copy()
    work['_DQ_MATNR'] = _matnr(work[objek_col])
    ausp_cluster_col = find_col(work, ('SAP_CLUSTER', 'CLUSTER'))
    if mara_has_cluster and ausp_cluster_col and exact_type:
        clusters = _codes(work[ausp_cluster_col])
        work['LOOKUP_MATERIAL_TYPE'] = [
            exact_type.get((cluster, matnr), '')
            for cluster, matnr in zip(clusters, work['_DQ_MATNR'])
        ]
    else:
        work['LOOKUP_MATERIAL_TYPE'] = work['_DQ_MATNR'].map(simple_type).fillna('')

    if rc == 'RPCONF_53.2':
        return _evaluate_bpp_mvgr_match(work, loader, stats, rc)

    bpp = _codes(work[value_col])
    scope = (
        _filled(work[value_col])
        & bpp.ne('ZZZZZZZZZZ')
        & work['LOOKUP_MATERIAL_TYPE'].astype(str).str.upper().str.startswith('ZFG')
    )
    scoped = work.loc[scope].copy()
    if scoped.empty:
        return _no_rows_after_filters(f'{rc}: нет заполненных BPP-кодов для материалов MTART LIKE ZFG%', stats)

    valid_codes, reference_name = _resolve_bpp_reference(loader, atinn_needed)
    if not valid_codes:
        return _empty_result(
            f'{rc}: нет справочника BPP. В CAWN_M/CAWNT_M нет значений ATWRT.',
            stats,
        )
    stats['reference'] = reference_name

    scoped['LOOKUP_BPP_REFERENCE'] = stats['reference']
    ok = _codes(scoped[value_col]).map(lambda code: _bpp_code_matches(code, valid_codes))
    stats['evaluated'] = len(scoped)
    return _result(scoped, ok, rc, stats)


def _marc_with_material_context(marc: pd.DataFrame, loader: Callable[[str], pd.DataFrame], rule_code: str):
    stats = {'input': len(marc) if marc is not None else 0}
    if marc is None or marc.empty:
        return None, stats, f'{rule_code}: MARC пуст'
    matnr_col = find_col(marc, ('MATNR', 'material_code', 'MATERIAL'))
    if not matnr_col:
        return None, stats, f'{rule_code}: MARC.MATNR не найден'
    mara = _load(loader, 'MARA')
    exact_type, simple_type, mara_has_cluster = _material_type_lookup(mara)
    if not simple_type:
        return None, stats, f'{rule_code}: MARA.MATNR/MTART не найдены'
    from utils.dm_product_plant import apply_is_basic_scope, apply_ru_marc_plant_scope
    work, plant_col, plant_skip = apply_ru_marc_plant_scope(marc)
    if plant_skip:
        return None, stats, f'{rule_code}: {plant_skip}'
    stats['after_plant_scope'] = len(work)
    if work.empty:
        stats['no_rows_after_filters'] = True
        return None, stats, f'{rule_code}: нет строк MARC с Plnt/WERKS 36*/38*/39* ({plant_col})'
    work = apply_is_basic_scope(work).copy()
    stats['after_basic_scope'] = len(work)
    work['_DQ_MATNR'] = _matnr(work[matnr_col])
    cluster_col = find_col(work, ('SAP_CLUSTER', 'CLUSTER'))
    if mara_has_cluster and cluster_col and exact_type:
        clusters = _codes(work[cluster_col])
        work['LOOKUP_MATERIAL_TYPE'] = [
            exact_type.get((cluster, matnr), '')
            for cluster, matnr in zip(clusters, work['_DQ_MATNR'])
        ]
    else:
        work['LOOKUP_MATERIAL_TYPE'] = work['_DQ_MATNR'].map(simple_type).fillna('')
    english, _spras = _english_makt(_load(loader, 'MAKT'))
    makt_matnr = find_col(english, ('MATNR', 'material_code', 'MATERIAL'))
    maktx_col = find_col(english, ('MAKTX', 'material_description'))
    if english.empty or not makt_matnr or not maktx_col:
        return None, stats, f'{rule_code}: MAKT.MAKTX (SPRAS=E) не найден — нельзя применить NOT LIKE %ABP%'
    keys = _matnr(english[makt_matnr])
    values = english[maktx_col]
    valid = keys.ne('0') & _filled(values)
    lookup = (
        pd.DataFrame({'key': keys.loc[valid], 'value': values.loc[valid]})
        .drop_duplicates('key', keep='first')
        .set_index('key')['value']
        .to_dict()
    )
    work['LOOKUP_MATERIAL_DESCRIPTION'] = work['_DQ_MATNR'].map(lookup)
    work, desc_skip = _apply_marc_description_filters(work, rule_code, stats)
    if desc_skip:
        return None, stats, desc_skip
    return work, stats, None


def _apply_marc_description_filters(work: pd.DataFrame, rule_code: str, stats: dict):
    desc = work['LOOKUP_MATERIAL_DESCRIPTION']
    if int(_filled(desc).sum()) == 0:
        return None, f'{rule_code}: MARC не сджойнился с описанием по MATNR'
    work = work.loc[_filled(desc) & ~desc.astype(str).str.contains('ABP', case=False, na=False)].copy()
    stats['after_abp'] = len(work)
    if work.empty:
        stats['no_rows_after_filters'] = True
        return None, f'{rule_code}: нет строк MARC после фильтра ABP'
    return work, None


def _mara_status_lookup(mara: pd.DataFrame) -> tuple[dict, dict, bool]:
    matnr_col = find_col(mara, ('MATNR', 'material_code', 'MATERIAL'))
    status_col = find_col(mara, ('MSTAE', 'material_status_code', 'CROSS_PLANT_MATERIAL_STATUS'))
    cluster_col = find_col(mara, ('SAP_CLUSTER', 'CLUSTER'))
    if not matnr_col or not status_col:
        return {}, {}, False
    exact = {}
    simple = {}
    for idx in mara.index:
        matnr = _matnr(pd.Series([mara.at[idx, matnr_col]])).iloc[0]
        status = _codes(pd.Series([mara.at[idx, status_col]])).iloc[0]
        cluster = _codes(pd.Series([mara.at[idx, cluster_col]])).iloc[0] if cluster_col else ''
        if matnr:
            simple.setdefault(matnr, status)
            if cluster:
                exact.setdefault((cluster, matnr), status)
    return exact, simple, bool(cluster_col)


def _finished_or_semi(material_type: pd.Series) -> pd.Series:
    types = material_type.astype(str).str.strip().str.upper()
    listed = frozenset({'ZFG', 'ZFGS', 'ZFGM', 'ZFGA', 'ZFGC', 'ZNVM', 'ZSF', 'ZNVL', 'ZSFT', 'ZRWT'})
    return types.isin(listed) | types.str.startswith('ZRW') | types.str.startswith('ZSF')


def evaluate_rpconf_160_4(
    marc: pd.DataFrame,
    value_col: str,
    loader: Callable[[str], pd.DataFrame],
) -> dict:
    rc = 'RPCONF_160.4'
    work, stats, skip = _marc_with_material_context(marc, loader, rc)
    stats['evaluated'] = 0
    stats['skipped_empty_mtvfp'] = 0
    if skip:
        return _empty_result(skip, stats)
    mtvfp_col = value_col if value_col in work.columns else find_col(work, ('MTVFP', 'availability_checking_group'))
    if not mtvfp_col:
        return _empty_result(f'{rc}: MARC.MTVFP не найден', stats)
    znvm = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.upper().eq('ZNVM')
    filled = _filled(work[mtvfp_col])
    stats['skipped_empty_mtvfp'] = int((znvm & ~filled).sum())
    scoped = work.loc[znvm & filled].copy()
    if scoped.empty:
        return _no_rows_after_filters(f'{rc}: нет заполненного MTVFP для MTART=ZNVM', stats)
    ok = _codes(scoped[mtvfp_col]).isin({'02', 'Z2'})
    stats['evaluated'] = len(scoped)
    return _result(scoped, ok, rc, stats)


def evaluate_rpconf_284_1(
    marc: pd.DataFrame,
    value_col: str,
    loader: Callable[[str], pd.DataFrame],
) -> dict:
    rc = 'RPCONF_284.1'
    work, stats, skip = _marc_with_material_context(marc, loader, rc)
    stats['evaluated'] = 0
    stats['skipped_empty_dismm'] = 0
    if skip:
        return _empty_result(skip, stats)
    dismm_col = value_col if value_col in work.columns else find_col(work, ('DISMM', 'mrp_type'))
    mmsta_col = find_col(work, ('MMSTA', 'material_status_code'))
    if not dismm_col or not mmsta_col:
        return _empty_result(f'{rc}: MARC.DISMM/MMSTA не найдены', stats)
    exact_status, simple_status, mara_has_cluster = _mara_status_lookup(_load(loader, 'MARA'))
    if not simple_status and not exact_status:
        return _empty_result(f'{rc}: MARA.MSTAE не найден', stats)
    cluster_col = find_col(work, ('SAP_CLUSTER', 'CLUSTER'))
    if mara_has_cluster and cluster_col and exact_status:
        clusters = _codes(work[cluster_col])
        work['LOOKUP_CROSS_PLANT_STATUS'] = [
            exact_status.get((cluster, matnr), '')
            for cluster, matnr in zip(clusters, work['_DQ_MATNR'])
        ]
    else:
        work['LOOKUP_CROSS_PLANT_STATUS'] = work['_DQ_MATNR'].map(simple_status).fillna('')

    filled = _filled(work[dismm_col])
    # MMSTA 99 здесь обязателен в scope. Исключение 99/98/97 есть только у RPCOMP_148.1.
    plant_blocked = _codes(work[mmsta_col]).eq('99')
    in_type = _finished_or_semi(work['LOOKUP_MATERIAL_TYPE'])
    stats['skipped_empty_dismm'] = int((~filled).sum())
    scoped = work.loc[filled & plant_blocked & in_type].copy()
    if scoped.empty:
        return _no_rows_after_filters(f'{rc}: нет заполненного DISMM при MMSTA=99 для готовой и полуготовой продукции', stats)
    dismm = _codes(scoped[dismm_col])
    cross_blocked = _codes(scoped['LOOKUP_CROSS_PLANT_STATUS']).eq('99')
    ok = (cross_blocked & dismm.eq('ND')) | (~cross_blocked & dismm.isin({'X0', 'ND'}))
    stats['evaluated'] = len(scoped)
    return _result(scoped, ok, rc, stats)


def evaluate_rpconf_284_2(
    marc: pd.DataFrame,
    value_col: str,
    loader: Callable[[str], pd.DataFrame],
) -> dict:
    rc = 'RPCONF_284.2'
    work, stats, skip = _marc_with_material_context(marc, loader, rc)
    stats['evaluated'] = 0
    stats['skipped_empty_dismm'] = 0
    if skip:
        return _empty_result(skip, stats)
    dismm_col = value_col if value_col in work.columns else find_col(work, ('DISMM', 'mrp_type'))
    mmsta_col = find_col(work, ('MMSTA', 'material_status_code'))
    if not dismm_col or not mmsta_col:
        return _empty_result(f'{rc}: MARC.DISMM/MMSTA не найдены', stats)
    filled = _filled(work[dismm_col])
    plant_blocked = _codes(work[mmsta_col]).eq('99')
    zsps = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.strip().str.upper().eq('ZSPS')
    stats['skipped_empty_dismm'] = int((zsps & ~filled).sum())
    scoped = work.loc[filled & plant_blocked & zsps].copy()
    if scoped.empty:
        return _no_rows_after_filters(f'{rc}: нет заполненного DISMM при MMSTA=99 для MTART=ZSPS', stats)
    ok = _codes(scoped[dismm_col]).isin({'ZB', 'PD', 'ND'})
    stats['evaluated'] = len(scoped)
    return _result(scoped, ok, rc, stats)


KTGRM_MATERIAL_TYPES = frozenset({
    'ZFG', 'ZFGS', 'ZFGC', 'ZFGA', 'ZFGM', 'ZNVM', 'ZRE', 'ZSF', 'ZSV', 'ZSTL', 'ZRW',
})
SS_SM_HIERARCHY_L4 = frozenset({
    '01010012001', '01010012015', '01010012117', '01010012123', '01010012031',
    '01010012041', '01010012055', '01010022155', '01010012060', '01010032163',
    '01010012069', '01010012083', '01010012093', '01010012097', '01010012107',
    '01030042179', '01010032169', '01030052301', '01030052315', '01049882988',
    '01049992999', '01010022133', '01010022145', '01010012137',
})
SS_SM_HIERARCHY_L5 = '010100120832085'
SS_SM_HIERARCHY_L3 = '0206008'


def _zfill_code(series: pd.Series, width: int) -> pd.Series:
    codes = _codes(series)

    def _one(value: str) -> str:
        if not value:
            return ''
        if value.isdigit():
            return value.zfill(width)
        return value

    return codes.map(_one)


def _mara_code_lookup(mara: pd.DataFrame, column_names: Sequence[str]) -> dict:
    matnr_col = find_col(mara, ('MATNR', 'material_code', 'MATERIAL'))
    value_col = find_col(mara, column_names)
    if mara is None or mara.empty or not matnr_col or not value_col:
        return {}
    keys = _matnr(mara[matnr_col])
    values = _codes(mara[value_col])
    out = {}
    for key, value in zip(keys, values):
        if key and key != '0' and value and key not in out:
            out[key] = value
    return out


def _description_lookup(makt: pd.DataFrame) -> dict:
    english, _spras = _english_makt(makt)
    makt_matnr = find_col(english, ('MATNR', 'material_code', 'MATERIAL'))
    maktx_col = find_col(english, ('MAKTX', 'material_description'))
    if english.empty or not makt_matnr or not maktx_col:
        return {}
    keys = _matnr(english[makt_matnr])
    values = english[maktx_col]
    valid = keys.ne('0') & _filled(values)
    frame = pd.DataFrame({'key': keys.loc[valid], 'value': values.loc[valid]})
    return frame.drop_duplicates('key', keep='first').set_index('key')['value'].to_dict()


def _mvke_with_material_context(
    mvke: pd.DataFrame,
    loader: Callable[[str], pd.DataFrame],
    rule_code: str,
    exclude_abp: bool = True,
):
    stats = {'input': len(mvke) if mvke is not None else 0}
    if mvke is None or mvke.empty:
        return None, stats, f'{rule_code}: MVKE пуст'
    matnr_col = find_col(mvke, ('MATNR', 'material_code', 'MATERIAL'))
    if not matnr_col:
        return None, stats, f'{rule_code}: MVKE.MATNR не найден'
    mara = _load(loader, 'MARA')
    types = _mara_code_lookup(mara, ('MTART', 'material_type_code'))
    groups = _mara_code_lookup(mara, ('MATKL', 'material_group_code'))
    if not types:
        return None, stats, f'{rule_code}: MARA.MATNR/MTART не найдены'
    if not groups:
        return None, stats, f'{rule_code}: MARA.MATKL не найден'
    work = mvke.copy()
    work['_DQ_MATNR'] = _matnr(work[matnr_col])
    work['LOOKUP_MATERIAL_TYPE'] = work['_DQ_MATNR'].map(types).fillna('')
    work['LOOKUP_MATERIAL_GROUP'] = work['_DQ_MATNR'].map(groups).fillna('')
    descriptions = _description_lookup(_load(loader, 'MAKT'))
    if not descriptions:
        return None, stats, f'{rule_code}: MAKT.MAKTX (SPRAS=E) не найден'
    work['LOOKUP_MATERIAL_DESCRIPTION'] = work['_DQ_MATNR'].map(descriptions)
    desc = work['LOOKUP_MATERIAL_DESCRIPTION']
    if int(_filled(desc).sum()) == 0:
        return None, stats, f'{rule_code}: MVKE не сджойнился с MAKT по MATNR'
    if not exclude_abp:
        stats['after_abp'] = len(work)
        return work, stats, None
    desc = work['LOOKUP_MATERIAL_DESCRIPTION']
    work = work.loc[_filled(desc) & ~desc.astype(str).str.contains('ABP', case=False, na=False)].copy()
    stats['after_abp'] = len(work)
    return work, stats, None


def _product_hierarchy_scope(work: pd.DataFrame) -> tuple[Optional[pd.Series], Optional[str]]:
    l4_col = find_col(work, ('product_hierarchy_l4_code', 'PRODH_L4'))
    l5_col = find_col(work, ('product_hierarchy_l5_code', 'PRODH_L5'))
    l3_col = find_col(work, ('product_hierarchy_l3_code', 'PRODH_L3'))
    if l4_col or l5_col or l3_col:
        hit = pd.Series(False, index=work.index)
        if l4_col:
            hit = hit | _codes(work[l4_col]).isin(SS_SM_HIERARCHY_L4)
        if l5_col:
            hit = hit | _codes(work[l5_col]).eq(SS_SM_HIERARCHY_L5)
        if l3_col:
            hit = hit | _codes(work[l3_col]).eq(SS_SM_HIERARCHY_L3)
        return hit, None
    prodh_col = find_col(work, ('PRODH', 'PRDHA', 'product_hierarchy', 'product_hierarchy_code'))
    if not prodh_col:
        return None, 'MVKE.PRODH не найден'
    text = _codes(work[prodh_col])
    hit = (
        text.str[:11].isin(SS_SM_HIERARCHY_L4)
        | text.str[:15].eq(SS_SM_HIERARCHY_L5)
        | text.eq(SS_SM_HIERARCHY_L5)
        | text.str[:7].eq(SS_SM_HIERARCHY_L3)
        | text.eq(SS_SM_HIERARCHY_L3)
    )
    return hit, None


def evaluate_rpcomp_149_1(
    mvke: pd.DataFrame,
    value_col: str,
    loader: Callable[[str], pd.DataFrame],
) -> dict:
    rc = 'RPCOMP_149.1'
    work, stats, skip = _mvke_with_material_context(mvke, loader, rc)
    stats['evaluated'] = 0
    if skip:
        return _empty_result(skip, stats)
    ktgrm_col = value_col if value_col in work.columns else find_col(work, ('KTGRM', 'account_assignmnet_group_code', 'account_assignment_group_code'))
    vkorg_col = find_col(work, ('VKORG', 'sales_org_code', 'SALES_ORG'))
    if not ktgrm_col or not vkorg_col:
        return _empty_result(f'{rc}: MVKE.KTGRM/VKORG не найдены', stats)
    material_type = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.strip().str.upper()
    material_group = work['LOOKUP_MATERIAL_GROUP'].astype(str).str.strip().str.upper()
    sales_org = _zfill_code(work[vkorg_col], 4)
    scope = (
        material_type.isin(KTGRM_MATERIAL_TYPES)
        & sales_org.ne('')
        & sales_org.ne('0001')
        & material_group.ne('')
        & material_group.ne('1110000')
    )
    scoped = work.loc[scope].copy()
    stats['evaluated'] = len(scoped)
    if scoped.empty:
        return _no_rows_after_filters(f'{rc}: нет строк MVKE в scope KTGRM', stats)
    ok = _filled(scoped[ktgrm_col])
    return _result(scoped, ok, rc, stats)


def _technical_so_scope(work: pd.DataFrame):
    vkorg_col = find_col(work, ('VKORG', 'sales_org_code', 'SALES_ORG'))
    vtweg_col = find_col(work, ('VTWEG', 'distribution_channel_code', 'DCHL'))
    if not vkorg_col or not vtweg_col:
        return None, 'MVKE.VKORG/VTWEG не найдены'
    hierarchy, hierarchy_skip = _product_hierarchy_scope(work)
    if hierarchy_skip:
        return None, hierarchy_skip
    material_type = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.strip().str.upper()
    material_group = work['LOOKUP_MATERIAL_GROUP'].astype(str).str.strip().str.upper()
    sales_org = _zfill_code(work[vkorg_col], 4)
    channel = _zfill_code(work[vtweg_col], 2)
    scope = (
        material_group.ne('1110000')
        & material_type.str.startswith('ZFG')
        & sales_org.eq('0001')
        & channel.eq('01')
        & hierarchy.eq(True)
    )
    return scope, None


def evaluate_rpcomp_153_1(
    mvke: pd.DataFrame,
    value_col: str,
    loader: Callable[[str], pd.DataFrame],
) -> dict:
    rc = 'RPCOMP_153.1'
    work, stats, skip = _mvke_with_material_context(mvke, loader, rc)
    stats['evaluated'] = 0
    if skip:
        return _empty_result(skip, stats)
    flag_col = value_col if value_col in work.columns else find_col(work, ('ZZ_KONDM', 'ss_sm_flag'))
    if not flag_col:
        return _empty_result(f'{rc}: MVKE.ZZ_KONDM не найден', stats)
    scope, scope_skip = _technical_so_scope(work)
    if scope_skip:
        return _empty_result(f'{rc}: {scope_skip}', stats)
    scoped = work.loc[scope].copy()
    stats['evaluated'] = len(scoped)
    if scoped.empty:
        return _no_rows_after_filters(f'{rc}: нет строк MVKE в scope ZZ_KONDM', stats)
    ok = _filled(scoped[flag_col])
    return _result(scoped, ok, rc, stats)


def evaluate_rpcomp_199_1(
    mvke: pd.DataFrame,
    value_col: str,
    loader: Callable[[str], pd.DataFrame],
) -> dict:
    rc = 'RPCOMP_199.1'
    work, stats, skip = _mvke_with_material_context(mvke, loader, rc)
    stats['evaluated'] = 0
    if skip:
        return _empty_result(skip, stats)
    mtpos_col = value_col if value_col in work.columns else find_col(work, ('MTPOS', 'item_category_group_code'))
    if not mtpos_col:
        return _empty_result(f'{rc}: MVKE.MTPOS не найден', stats)
    material_type = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.strip().str.upper()
    scope = material_type.ne('') & material_type.ne('ZCDS')
    scoped = work.loc[scope].copy()
    stats['evaluated'] = len(scoped)
    if scoped.empty:
        return _no_rows_after_filters(f'{rc}: нет строк MVKE в scope MTPOS', stats)
    ok = _filled(scoped[mtpos_col])
    return _result(scoped, ok, rc, stats)


def evaluate_rpcomp_252_1(
    mvke: pd.DataFrame,
    value_col: str,
    loader: Callable[[str], pd.DataFrame],
) -> dict:
    rc = 'RPCOMP_252.1'
    work, stats, skip = _mvke_with_material_context(mvke, loader, rc)
    stats['evaluated'] = 0
    if skip:
        return _empty_result(skip, stats)
    kondm_col = value_col if value_col in work.columns else find_col(work, ('KONDM', 'material_price_group_code'))
    if not kondm_col:
        return _empty_result(f'{rc}: MVKE.KONDM не найден', stats)
    scope, scope_skip = _technical_so_scope(work)
    if scope_skip:
        return _empty_result(f'{rc}: {scope_skip}', stats)
    scoped = work.loc[scope].copy()
    stats['evaluated'] = len(scoped)
    if scoped.empty:
        return _no_rows_after_filters(f'{rc}: нет строк MVKE в scope KONDM', stats)
    ok = _filled(scoped[kondm_col])
    return _result(scoped, ok, rc, stats)


MVGR3_FINISHED_TYPES = frozenset({'ZFG', 'ZFGS', 'ZFGC', 'ZFGA', 'ZFGM', 'ZNVM'})
MVGR3_SEMI_TYPES = frozenset({'ZSF', 'ZNVL'})
MVGR3_SEMI_GROUPS = frozenset({'1001009', '1003012'})


def evaluate_rpcomp_262_1(
    mvke: pd.DataFrame,
    value_col: str,
    loader: Callable[[str], pd.DataFrame],
) -> dict:
    rc = 'RPCOMP_262.1'
    work, stats, skip = _mvke_with_material_context(mvke, loader, rc, exclude_abp=False)
    stats['evaluated'] = 0
    if skip:
        return _empty_result(skip, stats)
    mvgr3_col = value_col if value_col in work.columns else find_col(work, ('MVGR3', 'pack_type_code'))
    if not mvgr3_col:
        return _empty_result(f'{rc}: MVKE.MVGR3 не найден', stats)
    material_type = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.strip().str.upper()
    material_group = work['LOOKUP_MATERIAL_GROUP'].astype(str).str.strip().str.upper()
    scope = material_type.isin(MVGR3_FINISHED_TYPES) | (
        material_type.isin(MVGR3_SEMI_TYPES) & material_group.isin(MVGR3_SEMI_GROUPS)
    )
    scoped = work.loc[scope].copy()
    stats['evaluated'] = len(scoped)
    if scoped.empty:
        return _no_rows_after_filters(f'{rc}: нет строк MVKE в scope MVGR3', stats)
    ok = _filled(scoped[mvgr3_col])
    return _result(scoped, ok, rc, stats)


MVGR_BRAND_GROUPS = frozenset({'1001004', '1001022', '1001024'})


def _mvke_brand_flavour_scope(work: pd.DataFrame) -> pd.Series:
    material_type = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.strip().str.upper()
    material_group = work['LOOKUP_MATERIAL_GROUP'].astype(str).str.strip().str.upper()
    pack_col = find_col(work, ('MVGR3', 'pack_type_code'))
    pack = _codes(work[pack_col]) if pack_col else pd.Series('', index=work.index)
    finished = material_type.isin(MVGR3_FINISHED_TYPES)
    syrup = material_type.isin({'ZSF', 'ZNVL'}) & material_group.eq('1001009') & pack.eq('ZSY')
    raw = material_type.eq('ZRW') & material_group.isin(MVGR_BRAND_GROUPS)
    nvl = material_type.eq('ZNVL') & material_group.isin({'1001022', '1001024'})
    return finished | syrup | raw | nvl


def _evaluate_mvke_completeness(mvke, value_col, loader, rule_code, column_names, scope_mask, missing, exclude_abp):
    work, stats, skip = _mvke_with_material_context(mvke, loader, rule_code, exclude_abp=exclude_abp)
    stats['evaluated'] = 0
    if skip:
        return _empty_result(skip, stats)
    checked = value_col if value_col in work.columns else find_col(work, column_names)
    if not checked:
        return _empty_result(f'{rule_code}: {missing}', stats)
    scoped = work.loc[scope_mask(work)].copy()
    stats['evaluated'] = len(scoped)
    if scoped.empty:
        return _no_rows_after_filters(f'{rule_code}: нет строк MVKE после фильтров', stats)
    return _result(scoped, _filled(scoped[checked]), rule_code, stats)


def evaluate_rpcomp_263_1(mvke, value_col, loader):
    def scope(work):
        material_type = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.strip().str.upper()
        material_group = work['LOOKUP_MATERIAL_GROUP'].astype(str).str.strip().str.upper()
        return material_type.isin(MVGR3_FINISHED_TYPES) | (
            material_type.isin(MVGR3_SEMI_TYPES) & material_group.eq('1003012')
        )
    return _evaluate_mvke_completeness(
        mvke, value_col, loader, 'RPCOMP_263.1', ('MVGR4', 'pack_size_code'),
        scope, 'MVKE.MVGR4 не найден', False,
    )


def evaluate_rpcomp_264_1(mvke, value_col, loader):
    def scope(work):
        material_type = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.strip().str.upper()
        return material_type.isin(MVGR3_FINISHED_TYPES)
    return _evaluate_mvke_completeness(
        mvke, value_col, loader, 'RPCOMP_264.1', ('MVGR5', 'sales_unit_code'),
        scope, 'MVKE.MVGR5 не найден', False,
    )


def evaluate_rpcomp_290_1(mvke, value_col, loader):
    def scope(work):
        material_type = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.strip().str.upper()
        return material_type.isin(MVGR3_FINISHED_TYPES | {'ZRW', 'ZSF'})
    return _evaluate_mvke_completeness(
        mvke, value_col, loader, 'RPCOMP_290.1', ('PRODH', 'product_hierarchy_code'),
        scope, 'MVKE.PRODH не найден', False,
    )


def evaluate_rpcomp_30_1(mvke, value_col, loader):
    return _evaluate_mvke_completeness(
        mvke, value_col, loader, 'RPCOMP_30.1', ('MVGR1', 'brand_code'),
        _mvke_brand_flavour_scope, 'MVKE.MVGR1 не найден', False,
    )


def evaluate_rpcomp_65_1(mvke, value_col, loader):
    return _evaluate_mvke_completeness(
        mvke, value_col, loader, 'RPCOMP_65.1', ('MVGR2', 'flavour_code'),
        _mvke_brand_flavour_scope, 'MVKE.MVGR2 не найден', False,
    )


def evaluate_rpconf_149_8(mvke, value_col, loader):
    rc = 'RPCONF_149.8'
    work, stats, skip = _mvke_with_material_context(mvke, loader, rc)
    stats['evaluated'] = 0
    if skip:
        return _empty_result(skip, stats)
    ktgrm_col = value_col if value_col in work.columns else find_col(work, ('KTGRM', 'account_assignmnet_group_code', 'account_assignment_group_code'))
    vkorg_col = find_col(work, ('VKORG', 'sales_org_code', 'SALES_ORG'))
    if not ktgrm_col or not vkorg_col:
        return _empty_result(f'{rc}: MVKE.KTGRM/VKORG не найдены', stats)
    material_type = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.strip().str.upper()
    material_group = work['LOOKUP_MATERIAL_GROUP'].astype(str).str.strip().str.upper()
    sales_org = _zfill_code(work[vkorg_col], 4)
    scope = (
        _filled(work[ktgrm_col])
        & material_type.eq('ZSPS')
        & sales_org.ne('0001')
        & material_group.ne('1110000')
    )
    scoped = work.loc[scope].copy()
    stats['evaluated'] = len(scoped)
    if scoped.empty:
        return _no_rows_after_filters(f'{rc}: нет строк MVKE в scope KTGRM ZSPS', stats)
    ok = _codes(scoped[ktgrm_col]).isin({'86', '20'})
    return _result(scoped, ok, rc, stats)


def _evaluate_mtpos_allowed(mvke, value_col, loader, rule_code, material_type_code, allowed, exclude_abp=True):
    work, stats, skip = _mvke_with_material_context(mvke, loader, rule_code, exclude_abp=exclude_abp)
    stats['evaluated'] = 0
    if skip:
        return _empty_result(skip, stats)
    mtpos_col = value_col if value_col in work.columns else find_col(work, ('MTPOS', 'item_category_group_code'))
    if not mtpos_col:
        return _empty_result(f'{rule_code}: MVKE.MTPOS не найден', stats)
    if isinstance(material_type_code, str):
        material_types = frozenset({material_type_code})
    else:
        material_types = frozenset(material_type_code)
    material_type = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.strip().str.upper()
    scope = material_type.isin(material_types) & _filled(work[mtpos_col])
    scoped = work.loc[scope].copy()
    stats['evaluated'] = len(scoped)
    if scoped.empty:
        return _no_rows_after_filters(f'{rule_code}: нет строк MVKE в scope MTPOS', stats)
    ok = _codes(scoped[mtpos_col]).isin(allowed)
    return _result(scoped, ok, rule_code, stats)


def evaluate_rpconf_199_6(mvke, value_col, loader):
    return _evaluate_mtpos_allowed(mvke, value_col, loader, 'RPCONF_199.6', 'ZNVM', frozenset({'NORM', 'ZFGR', 'ZCVI', 'ZFGM'}))


def evaluate_rpconf_199_7(mvke, value_col, loader):
    return _evaluate_mtpos_allowed(mvke, value_col, loader, 'RPCONF_199.7', 'ZSV', frozenset({'ZEIS', 'LEIS', 'NORM', 'ZLIS', 'LEIC'}))


def evaluate_rpconf_199_8(mvke, value_col, loader):
    return _evaluate_mtpos_allowed(mvke, value_col, loader, 'RPCONF_199.8', 'ZSTL', frozenset({'LEIS'}))


def evaluate_rpconf_199_10(mvke, value_col, loader):
    return _evaluate_mtpos_allowed(
        mvke, value_col, loader, 'RPCONF_199.10',
        frozenset({'ZFG', 'ZFGS', 'ZFGC'}), frozenset({'NORM'}),
    )


def evaluate_rpconf_199_11(mvke, value_col, loader):
    return _evaluate_mtpos_allowed(
        mvke, value_col, loader, 'RPCONF_199.11',
        frozenset({'ZRW', 'ZSF'}), frozenset({'ZRAW'}), exclude_abp=False,
    )


def evaluate_rpconf_199_9(mvke, value_col, loader):
    rc = 'RPCONF_199.9'
    work, stats, skip = _mvke_with_material_context(mvke, loader, rc)
    stats['evaluated'] = 0
    if skip:
        return _empty_result(skip, stats)
    mtpos_col = value_col if value_col in work.columns else find_col(work, ('MTPOS', 'item_category_group_code'))
    vtweg_col = find_col(work, ('VTWEG', 'distribution_channel_code', 'DCHL'))
    if not mtpos_col or not vtweg_col:
        return _empty_result(f'{rc}: MVKE.MTPOS/VTWEG не найдены', stats)
    material_type = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.strip().str.upper()
    channel = _zfill_code(work[vtweg_col], 2)
    scope = material_type.eq('ZSPS') & _filled(work[mtpos_col]) & channel.isin({'02', '04'})
    scoped = work.loc[scope].copy()
    stats['evaluated'] = len(scoped)
    if scoped.empty:
        return _no_rows_after_filters(f'{rc}: нет строк MVKE в scope MTPOS ZSPS', stats)
    mtpos = _codes(scoped[mtpos_col])
    channel = _zfill_code(scoped[vtweg_col], 2)
    ok = (channel.eq('02') & mtpos.eq('ZSPS')) | (channel.eq('04') & mtpos.eq('ZCSM'))
    return _result(scoped, ok, rc, stats)


def evaluate_rpconf_282_2(mvke, value_col, loader):
    rc = 'RPCONF_282.2'
    work, stats, skip = _mvke_with_material_context(mvke, loader, rc)
    stats['evaluated'] = 0
    if skip:
        return _empty_result(skip, stats)
    flag_col = value_col if value_col in work.columns else find_col(work, ('PRAT1', 'promotion_flag'))
    if not flag_col:
        return _empty_result(f'{rc}: MVKE.PRAT1 не найден', stats)
    material_type = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.strip().str.upper()
    description = work['LOOKUP_MATERIAL_DESCRIPTION'].astype(str)
    scope = material_type.str.startswith('ZFG') & description.str.contains(r'\(C\)', regex=True, na=False)
    scoped = work.loc[scope].copy()
    stats['evaluated'] = len(scoped)
    if scoped.empty:
        return _no_rows_after_filters(f'{rc}: нет строк MVKE с (C) в наименовании', stats)
    ok = _codes(scoped[flag_col]).eq('X')
    return _result(scoped, ok, rc, stats)


RU_JUICE_PACK = frozenset({'450'})
RU_CORE_HIERARCHY = frozenset({
    '010100120972097', '010100120412042', '010100120412041', '010100120152015', '010100120932093',
})
RU_CORE_PACK = frozenset({'492', '036', '040', '044', '045', '500', '450', '051'})
RU_CORE_PACK_WIDE = RU_CORE_PACK | frozenset({'117', '493', '525', '058'})


def _pack_size_codes(series: pd.Series) -> pd.Series:
    def _one(value: str) -> str:
        if value.isdigit():
            return value.zfill(3)
        return value

    return _codes(series).map(_one)


def _evaluate_prat_x(
    mvke, value_col, loader, rule_code, column_names,
    brand_codes, hierarchies, pack_sizes,
):
    work, stats, skip = _mvke_with_material_context(mvke, loader, rule_code)
    stats['evaluated'] = 0
    if skip:
        return _empty_result(skip, stats)
    flag_col = value_col if value_col in work.columns else find_col(work, column_names)
    pack_col = find_col(work, ('MVGR4', 'pack_size_code'))
    if not flag_col:
        return _empty_result(f'{rule_code}: {column_names[0]} не найден', stats)
    if not pack_col:
        return _empty_result(f'{rule_code}: MVKE.MVGR4 не найден', stats)
    material_type = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.strip().str.upper()
    scope = material_type.str.startswith('ZFG') & _pack_size_codes(work[pack_col]).isin(pack_sizes)
    if brand_codes:
        brand_col = find_col(work, ('MVGR1', 'brand_code'))
        if not brand_col:
            return _empty_result(f'{rule_code}: MVKE.MVGR1 не найден', stats)
        scope = scope & _codes(work[brand_col]).isin(brand_codes)
    if hierarchies:
        prodh_col = find_col(work, ('PRODH', 'product_hierarchy_code'))
        if not prodh_col:
            return _empty_result(f'{rule_code}: MVKE.PRODH не найден', stats)
        prodh = _codes(work[prodh_col])
        hit = pd.Series(False, index=work.index)
        for code in hierarchies:
            hit = hit | prodh.eq(code) | prodh.str.startswith(code)
        scope = scope & hit
    scoped = work.loc[scope].copy()
    stats['evaluated'] = len(scoped)
    if scoped.empty:
        return _no_rows_after_filters(f'{rule_code}: нет строк MVKE в scope {column_names[0]}', stats)
    ok = _codes(scoped[flag_col]).eq('X')
    return _result(scoped, ok, rule_code, stats)


def evaluate_rpconf_282_3(mvke, value_col, loader):
    return _evaluate_prat_x(
        mvke, value_col, loader, 'RPCONF_282.3', ('PRAT3', 'promotion_flag_3'),
        frozenset({'CIJ'}), None, RU_JUICE_PACK,
    )


def evaluate_rpconf_282_4(mvke, value_col, loader):
    return _evaluate_prat_x(
        mvke, value_col, loader, 'RPCONF_282.4', ('PRAT2', 'promotion_flag_2'),
        frozenset({'CIJ'}), None, RU_JUICE_PACK,
    )


def evaluate_rpconf_282_5(mvke, value_col, loader):
    return _evaluate_prat_x(
        mvke, value_col, loader, 'RPCONF_282.5', ('PRAT2', 'promotion_flag_2'),
        None, RU_CORE_HIERARCHY, RU_CORE_PACK,
    )


def evaluate_rpconf_282_6(mvke, value_col, loader):
    return _evaluate_prat_x(
        mvke, value_col, loader, 'RPCONF_282.6', ('PRAT2', 'promotion_flag_2'),
        None, RU_CORE_HIERARCHY, RU_CORE_PACK_WIDE,
    )


def _evaluate_zmm_brand(mvke, value_col, loader, rule_code, material_group, allowed):
    work, stats, skip = _mvke_with_material_context(mvke, loader, rule_code, exclude_abp=False)
    stats['evaluated'] = 0
    if skip:
        return _empty_result(skip, stats)
    brand_col = value_col if value_col in work.columns else find_col(work, ('MVGR1', 'brand_code'))
    if not brand_col:
        return _empty_result(f'{rule_code}: MVKE.MVGR1 не найден', stats)
    material_type = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.strip().str.upper()
    group = work['LOOKUP_MATERIAL_GROUP'].astype(str).str.strip().str.upper()
    brand = _codes(work[brand_col])
    in_group = material_type.eq('ZMM') & group.eq(material_group)
    scope = in_group & (~_filled(work[brand_col]) | brand.isin(allowed))
    scoped = work.loc[scope].copy()
    stats['evaluated'] = len(scoped)
    if scoped.empty:
        return _no_rows_after_filters(f'{rule_code}: нет строк MVKE в scope ZMM {material_group}', stats)
    ok = _codes(scoped[brand_col]).isin(allowed)
    return _result(scoped, ok, rule_code, stats)


def evaluate_rpcomp_30_2(mvke, value_col, loader):
    return _evaluate_zmm_brand(mvke, value_col, loader, 'RPCOMP_30.2', '1003004', frozenset({'YYY'}))


def evaluate_rpcomp_30_7(mvke, value_col, loader):
    return _evaluate_zmm_brand(
        mvke, value_col, loader, 'RPCOMP_30.7', '1003003', frozenset({'YYY', 'YA2', 'YA3'}),
    )


def _evaluate_ktgrm_equals(mvke, value_col, loader, rule_code, material_types, allowed, sales_org_op, sales_org_value):
    work, stats, skip = _mvke_with_material_context(mvke, loader, rule_code, exclude_abp=False)
    stats['evaluated'] = 0
    if skip:
        return _empty_result(skip, stats)
    ktgrm_col = value_col if value_col in work.columns else find_col(work, ('KTGRM', 'account_assignmnet_group_code', 'account_assignment_group_code'))
    vkorg_col = find_col(work, ('VKORG', 'sales_org_code', 'SALES_ORG'))
    if not ktgrm_col or not vkorg_col:
        return _empty_result(f'{rule_code}: MVKE.KTGRM/VKORG не найдены', stats)
    material_type = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.strip().str.upper()
    material_group = work['LOOKUP_MATERIAL_GROUP'].astype(str).str.strip().str.upper()
    sales_org = _zfill_code(work[vkorg_col], 4)
    if sales_org_op == 'eq':
        sales_scope = sales_org.eq(sales_org_value)
    else:
        sales_scope = sales_org.ne('') & sales_org.ne(sales_org_value)
    scope = (
        material_type.isin(material_types)
        & material_group.ne('')
        & material_group.ne('1110000')
        & sales_scope
    )
    scoped = work.loc[scope].copy()
    stats['evaluated'] = len(scoped)
    if scoped.empty:
        return _no_rows_after_filters(f'{rule_code}: нет строк MVKE в scope KTGRM', stats)
    ok = _codes(scoped[ktgrm_col]).isin(allowed)
    return _result(scoped, ok, rule_code, stats)


def evaluate_rpconf_149_10(mvke, value_col, loader):
    return _evaluate_ktgrm_equals(
        mvke, value_col, loader, 'RPCONF_149.10', frozenset({'ZRW'}), frozenset({'35'}), 'ne', '0001',
    )


def evaluate_rpconf_149_11(mvke, value_col, loader):
    return _evaluate_ktgrm_equals(
        mvke, value_col, loader, 'RPCONF_149.11', frozenset({'ZSF'}), frozenset({'C1'}), 'eq', '3600',
    )


def evaluate_rpconf_149_12(mvke, value_col, loader):
    return _evaluate_ktgrm_equals(
        mvke, value_col, loader, 'RPCONF_149.12', frozenset({'ZSF'}), frozenset({'35'}), 'ne', '3600',
    )


def evaluate_rpconf_290_1(mvke, value_col, loader):
    rc = 'RPCONF_290.1'
    work, stats, skip = _mvke_with_material_context(mvke, loader, rc, exclude_abp=False)
    stats['evaluated'] = 0
    if skip:
        return _empty_result(skip, stats)
    prodh_col = value_col if value_col in work.columns else find_col(work, ('PRODH', 'product_hierarchy_code'))
    if not prodh_col:
        return _empty_result(f'{rc}: MVKE.PRODH не найден', stats)
    material_type = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.strip().str.upper()
    scope = material_type.isin({'ZSF', 'ZSFT'}) & _filled(work[prodh_col])
    scoped = work.loc[scope].copy()
    stats['evaluated'] = len(scoped)
    if scoped.empty:
        return _no_rows_after_filters(f'{rc}: нет заполненного PRODH для ZSF/ZSFT', stats)
    ok = _codes(scoped[prodh_col]).eq('0205')
    return _result(scoped, ok, rc, stats)


MAABC_MATERIAL_TYPES = frozenset({'ZFG', 'ZFGS', 'ZFGC', 'ZNVM'})
MMSTA_EXCLUDED_FROM_MAABC = frozenset({'99', '98', '97'})


def _mara_type_name_lookup(mara: pd.DataFrame) -> dict:
    if mara is None or mara.empty:
        return {}
    matnr_col = find_col(mara, ('MATNR', 'material_code', 'MATERIAL'))
    mtart_col = find_col(mara, ('MTART', 'material_type_code'))
    name_col = find_col(mara, ('MAKTX', 'material_description', 'MAKTG'))
    if not matnr_col or not mtart_col or not name_col:
        return {}
    frame = pd.DataFrame({
        'key': _matnr(mara[matnr_col]),
        'mtart': _codes(mara[mtart_col]),
        'name': mara[name_col].where(_filled(mara[name_col]), ''),
    })
    frame = frame.loc[frame['key'].ne('') & frame['key'].ne('0')]
    frame = frame.drop_duplicates('key', keep='first')
    return {
        row.key: {'mtart': row.mtart, 'name': row.name}
        for row in frame.itertuples(index=False)
    }


def evaluate_rpcomp_148_1(
    marc: pd.DataFrame,
    value_col: str,
    loader: Callable[[str], pd.DataFrame],
) -> dict:
    rc = 'RPCOMP_148.1'
    stats = {'input': len(marc) if marc is not None else 0, 'evaluated': 0}
    if marc is None or marc.empty:
        return _empty_result(f'{rc}: MARC пуст', stats)
    from utils.dm_product_plant import apply_ru_marc_plant_scope
    work, _plant_col, plant_skip = apply_ru_marc_plant_scope(marc)
    if plant_skip:
        return _empty_result(f'{rc}: {plant_skip}', stats)
    if work.empty:
        return _no_rows_after_filters(f'{rc}: нет строк MARC с Plnt/WERKS 36*/38*/39*', stats)
    matnr_col = find_col(work, ('MATNR', 'material_code', 'MATERIAL'))
    mmsta_col = find_col(work, ('MMSTA', 'material_status_code'))
    maabc_col = value_col if value_col in work.columns else find_col(work, ('MAABC', 'abc_indicator'))
    if not matnr_col:
        return _empty_result(f'{rc}: MARC.MATNR не найден', stats)
    if not mmsta_col:
        return _empty_result(f'{rc}: MARC.MMSTA не найден', stats)
    if not maabc_col:
        return _empty_result(f'{rc}: MARC.MAABC не найден', stats)
    lookup = _mara_type_name_lookup(_load(loader, 'MARA'))
    if not lookup:
        return _empty_result(f'{rc}: MARA.MATNR/MTART/MAKTX не найдены', stats)
    work = work.copy()
    work['_DQ_MATNR'] = _matnr(work[matnr_col])
    work['LOOKUP_MATERIAL_TYPE'] = work['_DQ_MATNR'].map(lambda key: (lookup.get(key) or {}).get('mtart', ''))
    work['LOOKUP_MATERIAL_DESCRIPTION'] = work['_DQ_MATNR'].map(lambda key: (lookup.get(key) or {}).get('name', ''))
    work, desc_skip = _apply_marc_description_filters(work, rc, stats)
    if desc_skip:
        return _empty_result(desc_skip, stats)
    mmsta = _codes(work[mmsta_col])
    material_type = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.upper()
    # Пустой MMSTA остаётся в проверке: исключаются только 99, 98 и 97.
    scope = (
        material_type.isin(MAABC_MATERIAL_TYPES)
        & ~mmsta.isin(MMSTA_EXCLUDED_FROM_MAABC)
    )
    scoped = work.loc[scope].copy()
    stats['evaluated'] = len(scoped)
    if scoped.empty:
        return _no_rows_after_filters(f'{rc}: нет строк MARC для MAABC после MMSTA/MTART/RU/ABP', stats)
    ok = _filled(scoped[maabc_col])
    return _result(scoped, ok, rc, stats)


DISMM_COMPLETENESS_TYPES = frozenset({
    'ZWST', 'ZFGM', 'ZCDC', 'ZCDU', 'ZFGP', 'ZFG', 'ZSPF', 'ZFGS', 'ZKIT', 'ZAP',
    'ZFGA', 'ZOT', 'ZMM', 'ZRWT', 'ZNVM', 'ZMMN', 'ZCDE', 'ZEM', 'ZPAL', 'ZCDS',
    'ZSF', 'ZRW', 'ZNVL', 'ZSFT', 'ZSFB', 'ZSPS', 'ZFGC',
})
BESKZ_COMPLETENESS_TYPES = frozenset({
    'ZFGM', 'ZFGP', 'ZFG', 'ZSPF', 'ZFGS', 'ZAP', 'ZFGA', 'ZOT', 'ZMM', 'ZIS',
    'ZRWT', 'ZNVM', 'ZMMN', 'ZEM', 'ZPAL', 'ZCDS', 'ZSF', 'ZRW', 'ZNVL', 'ZSFT',
    'ZSFB', 'ZFGC',
})


def _evaluate_marc_completeness(
    marc: pd.DataFrame,
    value_col: str,
    loader: Callable[[str], pd.DataFrame],
    rule_code: str,
    column_names: Sequence[str],
    material_types: frozenset,
    missing_column: str,
) -> dict:
    work, stats, skip = _marc_with_material_context(marc, loader, rule_code)
    stats['evaluated'] = 0
    if skip:
        return _empty_result(skip, stats)
    checked = value_col if value_col in work.columns else find_col(work, column_names)
    if not checked:
        return _empty_result(f'{rule_code}: {missing_column}', stats)
    in_type = work['LOOKUP_MATERIAL_TYPE'].astype(str).str.strip().str.upper().isin(material_types)
    scoped = work.loc[in_type].copy()
    stats['evaluated'] = len(scoped)
    if scoped.empty:
        return _no_rows_after_filters(f'{rule_code}: нет строк MARC после типа материала', stats)
    return _result(scoped, _filled(scoped[checked]), rule_code, stats)


def evaluate_rpcomp_284_1(
    marc: pd.DataFrame,
    value_col: str,
    loader: Callable[[str], pd.DataFrame],
) -> dict:
    return _evaluate_marc_completeness(
        marc, value_col, loader, 'RPCOMP_284.1',
        ('DISMM', 'mrp_type'), DISMM_COMPLETENESS_TYPES, 'MARC.DISMM не найден',
    )


def evaluate_rpcomp_288_1(
    marc: pd.DataFrame,
    value_col: str,
    loader: Callable[[str], pd.DataFrame],
) -> dict:
    return _evaluate_marc_completeness(
        marc, value_col, loader, 'RPCOMP_288.1',
        ('BESKZ', 'procurement_type'), BESKZ_COMPLETENESS_TYPES, 'MARC.BESKZ не найден',
    )


def _empty_mara_mmsta_keys(mara: pd.DataFrame):
    if mara is None or mara.empty:
        return None
    matnr_col = find_col(mara, ('MATNR', 'material_code', 'MATERIAL'))
    mmsta_col = find_col(mara, ('MMSTA',))
    if not matnr_col or not mmsta_col:
        return None
    keys = _matnr(mara[matnr_col])
    empty = ~_filled(mara[mmsta_col])
    return {key for key in keys.loc[empty].tolist() if key and key != '0'}


def _restrict_to_empty_mara_mmsta(df: pd.DataFrame, table_name: str, loader: Callable[[str], pd.DataFrame]):
    allowed = _empty_mara_mmsta_keys(_load(loader, 'MARA'))
    if allowed is None or df is None or df.empty:
        return df, None
    key_col = find_col(df, ('MATNR', 'material_code', 'MATERIAL', 'OBJEK'))
    if not key_col:
        return df.iloc[0:0].copy(), f'{table_name}: нет MATNR для фильтра пустого MARA.MMSTA'
    kept = df.loc[_matnr(df[key_col]).isin(allowed)].copy()
    if kept.empty:
        return kept, f'{table_name}: нет строк с пустым MARA.MMSTA'
    return kept, None


def evaluate_material_rule(
    df: pd.DataFrame,
    table_name: str,
    rule_code: str,
    value_col: str,
    loader: Callable[[str], pd.DataFrame],
) -> dict:
    rc = str(rule_code).strip().upper()
    table = str(table_name).strip().upper()
    df, mmsta_reason = _restrict_to_empty_mara_mmsta(df, table, loader)
    if mmsta_reason:
        return _no_rows_after_filters(mmsta_reason, {'input': 0, 'after_mmsta': 0})
    # Код не из этих множеств уходит в общий валидатор: пустая ячейка колонки станет ошибкой полноты.
    if rc in MARA_RULE_CODES and table == 'MARA':
        return evaluate_mara_rule(df, rc, value_col, _load(loader, 'MAKT'), loader)
    if rc in MAKT_RULE_CODES and table == 'MAKT':
        return evaluate_makt_rule(df, rc, value_col)
    if rc in AUSP_RULE_CODES and _is_material_ausp_table_name(table):
        return evaluate_ausp_bpp_rule(df, rc, value_col, loader, table_name=table)
    if rc in MARC_RULE_CODES and table == 'MARC':
        if rc == 'RPCOMP_148.1':
            return evaluate_rpcomp_148_1(df, value_col, loader)
        if rc == 'RPCOMP_284.1':
            return evaluate_rpcomp_284_1(df, value_col, loader)
        if rc == 'RPCOMP_288.1':
            return evaluate_rpcomp_288_1(df, value_col, loader)
        if rc == 'RPCONF_284.1':
            return evaluate_rpconf_284_1(df, value_col, loader)
        if rc == 'RPCONF_284.2':
            return evaluate_rpconf_284_2(df, value_col, loader)
        return evaluate_rpconf_160_4(df, value_col, loader)
    if rc in MVKE_RULE_CODES and table == 'MVKE':
        if rc in MVKE_PENDING_RULES:
            # Сверки каналов, BAN, иерархии и объёма. Имя множества историческое: правила уже исполняются.
            from utils.mvke_conformity_rules import evaluate_mvke_conformity
            return evaluate_mvke_conformity(df, rc, value_col, loader)
        if rc == 'RPCOMP_263.1':
            return evaluate_rpcomp_263_1(df, value_col, loader)
        if rc == 'RPCOMP_264.1':
            return evaluate_rpcomp_264_1(df, value_col, loader)
        if rc == 'RPCOMP_290.1':
            return evaluate_rpcomp_290_1(df, value_col, loader)
        if rc == 'RPCOMP_30.1':
            return evaluate_rpcomp_30_1(df, value_col, loader)
        if rc == 'RPCOMP_65.1':
            return evaluate_rpcomp_65_1(df, value_col, loader)
        if rc == 'RPCONF_149.8':
            return evaluate_rpconf_149_8(df, value_col, loader)
        if rc == 'RPCONF_199.6':
            return evaluate_rpconf_199_6(df, value_col, loader)
        if rc == 'RPCONF_199.7':
            return evaluate_rpconf_199_7(df, value_col, loader)
        if rc == 'RPCONF_199.8':
            return evaluate_rpconf_199_8(df, value_col, loader)
        if rc == 'RPCONF_199.9':
            return evaluate_rpconf_199_9(df, value_col, loader)
        if rc == 'RPCONF_199.10':
            return evaluate_rpconf_199_10(df, value_col, loader)
        if rc == 'RPCONF_199.11':
            return evaluate_rpconf_199_11(df, value_col, loader)
        if rc == 'RPCONF_282.2':
            return evaluate_rpconf_282_2(df, value_col, loader)
        if rc == 'RPCONF_282.3':
            return evaluate_rpconf_282_3(df, value_col, loader)
        if rc == 'RPCONF_282.4':
            return evaluate_rpconf_282_4(df, value_col, loader)
        if rc == 'RPCONF_282.5':
            return evaluate_rpconf_282_5(df, value_col, loader)
        if rc == 'RPCONF_282.6':
            return evaluate_rpconf_282_6(df, value_col, loader)
        if rc == 'RPCOMP_30.2':
            return evaluate_rpcomp_30_2(df, value_col, loader)
        if rc == 'RPCOMP_30.7':
            return evaluate_rpcomp_30_7(df, value_col, loader)
        if rc == 'RPCONF_149.10':
            return evaluate_rpconf_149_10(df, value_col, loader)
        if rc == 'RPCONF_149.11':
            return evaluate_rpconf_149_11(df, value_col, loader)
        if rc == 'RPCONF_149.12':
            return evaluate_rpconf_149_12(df, value_col, loader)
        if rc == 'RPCONF_290.1':
            return evaluate_rpconf_290_1(df, value_col, loader)
        if rc == 'RPCOMP_153.1':
            return evaluate_rpcomp_153_1(df, value_col, loader)
        if rc == 'RPCOMP_199.1':
            return evaluate_rpcomp_199_1(df, value_col, loader)
        if rc == 'RPCOMP_252.1':
            return evaluate_rpcomp_252_1(df, value_col, loader)
        if rc == 'RPCOMP_262.1':
            return evaluate_rpcomp_262_1(df, value_col, loader)
        return evaluate_rpcomp_149_1(df, value_col, loader)
    return _empty_result(f'{rc}: неверная таблица {table} для material evaluator')
