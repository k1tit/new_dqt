"""Разбор выгрузки, где заголовки SAP заданы фиксированным списком, а не первой строкой файла."""

from __future__ import annotations

import pandas as pd

AUSP_HEADER = (
    'MANDT', 'OBJEK', 'ATINN', 'ATZHL', 'MAFID', 'KLART', 'ADZHL', 'ATWRT', 'ATFLV',
    'ATAWE', 'ATFLB', 'ATAW1', 'ATCOD', 'ATTLV', 'ATTLB', 'ATPRZ', 'ATINC', 'ATAUT',
    'AENNR', 'DATUV', 'LKENZ', 'ATIMB', 'ATZIS', 'ATSRT', 'ATVGLART', 'DATUB',
    'DEC_VALUE_FROM', 'DEC_VALUE_TO', 'CURR_VALUE_FROM', 'CURR_VALUE_TO', 'CURRENCY',
    'DATE_FROM', 'DATE_TO', 'TIME_FROM', 'TIME_TO', 'PARTNER_GUID', 'CHANGED_AT',
    'CHANGED_BY', 'TYPE_BP_GUID',
)
MAKT_HEADER = ('MANDT', 'MATNR', 'SPRAS', 'MAKTX', 'MAKTG')
MARM_HEADER = (
    'MANDT', 'MATNR', 'MEINH', 'UMREZ', 'UMREN', 'EANNR', 'EAN11', 'NUMTP',
    'LAENG', 'BREIT', 'HOEHE', 'MEABM', 'VOLUM', 'VOLEH', 'BRGEW', 'GEWEI',
    'MESUB', 'ATINN', 'MESRT', 'XFHDW', 'XBEWW', 'KZWSO', 'MSEHI', 'BFLME_MARM',
    'GTIN_VARIANT', 'NEST_FTR', 'MAX_STACK', 'CAPAUSE', 'TY2TQ', '/CWM/TY2TQ',
)
MARC_HEADER = (
    'MANDT', 'MATNR', 'WERKS', 'MMSTA', 'NCOST', 'KAUTB', 'MTVFP', 'RGEKZ', 'XCHAR',
    'XCHPF', 'STLAN', 'QZGTP', 'ABCIN', 'CCFIX', 'STAWN', 'KAUSF', 'LOSGR', 'LVORM',
    'KZDKZ', 'PERIV', 'BSTFE', 'FIXLS', 'SCM_FIXPEG_PROD_SET', 'SCM_GRPRT', 'QMATV',
    'LADGR', 'SCM_LSUOM', 'DISLS', 'PSTAT', 'SCM_SHLF_LFE_REQ_MAX', 'MAXLZ', 'MAXLS',
    'BSTMA', 'MABST', 'MINLS', 'BSTMI', 'DISPO', 'DISMM', 'LGPRO', 'PRCTR', 'UEETK',
    '/CWM/TRAME',
)
MARA_HEADER = (
    'MANDT', 'MATNR', 'ERSDA', 'CREATED_AT_TIME', 'ERNAM', 'LAEDA', 'AENAM', 'VPSTA',
    'PSTAT', 'LVORM', 'MTART', 'MBRSH', 'MATKL', 'BISMT', 'MEINS', 'BSTME',
    'ZEINR', 'ZEIAR', 'ZEIVR', 'ZEIFO', 'AESZN', 'BLATT', 'BLANZ', 'FERTH',
    'FORMT', 'GROES', 'WRKST', 'NORMT', 'LABOR', 'EKWSL', 'BRGEW', 'NTGEW',
    'GEWEI', 'VOLUM', 'VOLEH', 'BEHVO', 'RAUBE', 'TEMPB', 'DISST', 'TRAGR',
    'STOFF', 'SPART', 'KUNNR', 'EANNR', 'WESCH', 'BWVOR', 'BWSCL', 'SAISO',
    'ETIAR', 'ETIFO', 'ENTAR', 'EAN11', 'NUMTP', 'LAENG', 'BREIT', 'HOEHE',
    'MEABM', 'PRDHA', 'AEKLK', 'CADKZ', 'QMPUR', 'ERGEW', 'ERGEI', 'ERVOL',
    'ERVOE', 'GEWTO', 'VOLTO', 'VABME', 'KZREV', 'KZKFG', 'XCHPF', 'VHART',
    'FUELG', 'STFAK', 'MAGRV', 'BEGRU', 'DATAB', 'LIQDT', 'SAISJ', 'PLGTP',
    'MLGUT', 'EXTWG', 'SATNR', 'ATTYP', 'KZKUP', 'KZNFM', 'PMATA', 'MSTAE',
    'MSTAV', 'MSTDE', 'MSTDV', 'TAKLV', 'RBNRM', 'MHDRZ', 'MHDHB', 'MHDLP',
    'INHME', 'INHAL', 'VPREH', 'ETIAG', 'INHBR', 'CMETH', 'CUOBF', 'KZUMW',
    'KOSCH', 'SPROF', 'NRFHG', 'MFRPN', 'MFRNR', 'BMATN', 'MPROF', 'KZWSM',
    'SAITY', 'PROFL', 'IHIVI', 'ILOOS', 'SERLV', 'KZGVH', 'XGCHP', 'KZEFF',
    'COMPL', 'IPRKZ', 'RDMHD', 'PRZUS', 'MTPOS_MARA', 'BFLME', 'MATFI', 'CMREL',
    'BBTYP', 'SLED_BBD', 'GTIN_VARIANT', 'GENNR', 'RMATP', 'GDS_RELEVANT', 'WEORA', 'HUTYP_DFLT',
    'PILFERABLE', 'WHSTC', 'WHMATGR', 'HNDLCODE', 'HAZMAT', 'HUTYP', 'TARE_VAR', 'MAXC',
    'MAXC_TOL', 'MAXL', 'MAXB', 'MAXH', 'MAXDIM_UOM', 'HERKL', 'MFRGR', 'QQTIME',
    'QQTIMEUOM', 'QGRP', 'SERIAL', 'PS_SMARTFORM', 'LOGUNIT', 'CWQREL', 'CWQPROC', 'CWQTOLGR',
    'ADPROF', 'IPMIPPRODUCT', 'ALLOW_PMAT_IGNO', 'MEDIUM', 'COMMODITY', 'ANIMAL_ORIGIN', 'TEXTILE_COMP_IND', 'LAST_CHANGED_TIME',
    'MATNR_EXTERNAL', 'CHML_CMPLNC_RLVNCE_IND', 'LOGISTICAL_MAT_CATEGORY', 'SALES_MATERIAL', 'IDENTIFICATION_TAG_TYPE', 'PRODUCTOID', 'SGT_CSGR', 'SGT_COVSA',
    'SGT_STAT', 'SGT_SCOPE', 'SGT_REL', 'ANP', 'PSM_CODE', 'FSH_MG_AT1', 'FSH_MG_AT2', 'FSH_MG_AT3',
    'FSH_SEALV', 'FSH_SEAIM', 'FSH_SC_MID', 'DUMMY_PRD_INCL_EEW_PS', 'SCM_MATID_GUID16', 'SCM_MATID_GUID22', 'SCM_MATURITY_DUR', 'SCM_SHLF_LFE_REQ_MIN',
    'SCM_SHLF_LFE_REQ_MAX', 'SCM_PUOM', 'RMATP_PB', 'PROD_SHAPE', 'MO_PROFILE_ID', 'OVERHANG_TRESH', 'BRIDGE_TRESH', 'BRIDGE_MAX_SLOPE',
    'HEIGHT_NONFLAT', 'HEIGHT_NONFLAT_UOM', 'SCM_KITCOMP', 'SCM_PROD_PAOOPT', 'SCM_BOD_DEPLVL', 'SCM_RESTRICT_INVBAL', 'SCM_DRP_GL_STOCK', 'SCM_EXCL_EXPEDITE',
    'NEWPROD_INDI', 'PRD_STARTDT', 'PRD_ENDDT', 'INV_PLN_MODE', 'FLAGCLASS', '/CWM/XCWMAT', '/CWM/VALUM', '/CWM/TOLGR',
    '/CWM/TARA', '/CWM/TARUM', '/BEV1/LULEINH', '/BEV1/LULDEGRP', '/BEV1/NESTRUCCAT', '/DSD/SL_TOLTYP', '/DSD/SV_CNT_GRP', '/DSD/VC_GROUP',
    '/SAPMP/KADU', '/SAPMP/ABMEIN', '/SAPMP/KADP', '/SAPMP/BRAD', '/SAPMP/SPBI', '/SAPMP/TRAD', '/SAPMP/KEDU', '/SAPMP/SPTR',
    '/SAPMP/FBDK', '/SAPMP/FBHK', '/SAPMP/RILI', '/SAPMP/FBAK', '/SAPMP/AHO', '/SAPMP/MIFRR', '/STTPEC/SERTYPE', '/STTPEC/SYNCACT',
    '/STTPEC/SYNCTIME', '/STTPEC/SYNCCHG', '/STTPEC/COUNTRY_REF', '/STTPEC/PRDCAT', '/VSO/R_TILT_IND', '/VSO/R_STACK_IND', '/VSO/R_BOT_IND', '/VSO/R_TOP_IND',
    '/VSO/R_STACK_NO', '/VSO/R_PAL_IND', '/VSO/R_PAL_OVR_D', '/VSO/R_PAL_OVR_W', '/VSO/R_PAL_B_HT', '/VSO/R_PAL_MIN_H', '/VSO/R_TOL_B_HT', '/VSO/R_NO_P_GVH',
    '/VSO/R_QUAN_UNIT', '/VSO/R_KZGVH_IND', 'PACKCODE', 'DG_PACK_STATUS', 'SRV_DURA', 'SRV_DURA_UOM', 'SRV_SERWI', 'SRV_ESCAL',
    'SOM_CYCLE', 'SOM_CYCLE_RULE', 'SOM_TC_SCHEMA', 'SOM_CTR_AUTORENEWAL', 'MCOND', 'RETDELC', 'LOGLEV_RETO', 'NSNID',
    'ICFA', 'RIC_ID', 'DFS_SENSITIVITY_KEY', 'DFS_MFRP2', 'OVLPN', 'ADSPC_SPC', 'VARID', 'MSBOOKPARTNO',
    'TOLERANCE_TYPE', 'DPCBT', 'XGRDT', 'IMATN', 'PICNUM', 'BSTAT', 'COLOR_ATINN', 'SIZE1_ATINN',
    'SIZE2_ATINN', 'COLOR', 'SIZE1', 'SIZE2', 'FREE_CHAR', 'CARE_CODE', 'BRAND_ID', 'FIBER_CODE1',
    'FIBER_PART1', 'FIBER_CODE2', 'FIBER_PART2', 'FIBER_CODE3', 'FIBER_PART3', 'FIBER_CODE4', 'FIBER_PART4', 'FIBER_CODE5',
    'FIBER_PART5', 'FASHGRD', 'MAKTX', 'MAKTG',
)

_AUSP_TABLES = frozenset({
    'AUSP',
    'AUSP 829.861',
    'AUSP_MATERIAL',
    'AUSP_CLASS',
    'AUSP_CLASSIFICATION',
})
_COLUMN_ALIASES = {
    'MARM': {
        'MATNR': ('MATNR', 'MATERIAL', 'MATERIALNUMBER', 'MATERIAL_NUMBER'),
        'MEINH': ('MEINH', 'AUN', 'AUNIT', 'ALTUNIT', 'ALTERNATIVEUNIT', 'ALTERNATIVEUNITOFMEASURE', 'ALTERNATIVE_UNIT'),
        'UMREZ': ('UMREZ', 'NUMERATOR', 'COUNTER'),
        'UMREN': ('UMREN', 'DENOMINATOR', 'DENOMIN', 'DENOM'),
        'EAN11': ('EAN11', 'EANUPC', 'EAN', 'EAN_UPC'),
    },
    'AUSP': {
        'OBJEK': ('OBJEK', 'OBJECT', 'OBJECTKEY', 'OBJECT_KEY'),
        'ATINN': ('ATINN', 'INTERNALCHARACTERISTIC', 'INTERNALCHAR', 'CHARACTERISTIC', 'INTCHAR'),
        'ATWRT': ('ATWRT', 'CHARACTERISTICVALUE', 'CHARVALUE', 'VALUE'),
        'ATFLV': ('ATFLV', 'ATLFV', 'INTERNALFLOATINGPOINT', 'FLOATVALUE', 'INTERNAL_FLOAT'),
        'KLART': ('KLART', 'CLASSTYPE', 'CLASS_TYPE'),
    },
    'ZMDM_BP_CODE': {
        'ATWRT4': ('ATWRT4', 'ATWRT', 'BP_CODE', 'BPCODE'),
        'MVGR1': ('MVGR1', 'BRAND', 'BPP_BRAND_CODE'),
        'MVGR2': ('MVGR2', 'FLAVOUR', 'FLAVOR', 'BPP_FLAVOUR_CODE'),
    },
    'ZMDM_PACK_CODE': {
        'PACKAGE_CODE': ('PACKAGE_CODE', 'PACK_CODE', 'PACKAGECODE', 'ATWRT'),
        'PACK_TYPE': ('PACK_TYPE', 'PACKTYPE', 'MVGR3'),
        'PACK_SIZE': ('PACK_SIZE', 'PACKSIZE', 'MVGR4'),
        'SALES_UNIT': ('SALES_UNIT', 'SALESUNIT', 'MVGR5'),
    },
}


def _norm(value) -> str:
    text = str(value or '').strip().upper()
    for ch in (' ', '_', '.', '/', '\\', '-'):
        text = text.replace(ch, '')
    return text


def fixed_header_for(table_name: str):
    name = str(table_name or '').strip().upper()
    if name == 'MAKT':
        return MAKT_HEADER, ('SPRAS', 'MAKTX', 'MATNR')
    if name == 'MARC':
        return MARC_HEADER, ('MATNR', 'WERKS')
    if name == 'MARA':
        return MARA_HEADER, (
            'MATNR', 'MTART', 'MAKTX', 'MATKL', 'MEINS', 'EAN11', 'WRKST',
            'MTPOS_MARA', 'RMATP', 'TEMPB', 'MHDHB', 'GEWEI', 'BRGEW', 'NTGEW',
        )
    if name == 'MARM':
        return MARM_HEADER, ('MATNR', 'MEINH')
    if name in _AUSP_TABLES:
        return AUSP_HEADER, ('ATINN', 'OBJEK', 'ATWRT')
    return None, ()


def _names_present(columns, needed) -> bool:
    have = {_norm(col) for col in columns}
    return all(_norm(name) in have for name in needed)


def _row_is_header(row, header) -> bool:
    if len(row) != len(header):
        return False
    return all(_norm(value) == _norm(name) for value, name in zip(row, header))


def _unique_header_names(values) -> list[str]:
    seen: dict[str, int] = {}
    out: list[str] = []
    for i, raw in enumerate(values):
        base = str(raw).strip() if raw is not None else ''
        if not base or base.lower() == 'nan':
            base = f'col_{i}'
        key = _norm(base)
        n = seen.get(key, 0)
        seen[key] = n + 1
        out.append(base if n == 0 else f'{base}_{n}')
    return out


def _promote_embedded_header(df: pd.DataFrame, table_name: str, header, needed) -> pd.DataFrame | None:
    """Первые строки иногда и есть техническая шапка, даже если ширина не совпала с константой."""
    tokens = {_norm(name) for name in header}
    needed_n = {_norm(name) for name in needed}
    limit = min(5, len(df))
    for i in range(limit):
        raw = [('' if pd.isna(v) else str(v).strip()) for v in df.iloc[i].tolist()]
        norms = [_norm(v) for v in raw]
        if not needed_n.issubset({v for v in norms if v}):
            continue
        nonempty = [v for v in norms if v]
        hits = sum(1 for v in nonempty if v in tokens)
        if not nonempty or hits / len(nonempty) < 0.6:
            continue
        out = df.iloc[i + 1:].copy()
        out.columns = _unique_header_names(raw)
        out.reset_index(drop=True, inplace=True)
        print(
            f'   [HEADER] {table_name}: строка {i + 1} была шапкой, '
            f'столбцы привязаны ({len(out.columns)})'
        )
        return out
    return None


def _bind_header_by_position(df: pd.DataFrame, table_name: str, header) -> pd.DataFrame:
    if _row_is_header(df.iloc[0].tolist(), header):
        out = df.iloc[1:].copy()
        out.columns = list(header)
        out.reset_index(drop=True, inplace=True)
        print(
            f'   [HEADER] {table_name}: первая строка была шапкой, '
            f'столбцы привязаны ({len(header)})'
        )
        return out
    current = [_norm(col) for col in df.columns]
    wanted = [_norm(name) for name in header]
    out = df.copy()
    out.columns = list(header)
    if current != wanted:
        print(
            f'   [HEADER] {table_name}: текущая шапка заменена технической '
            f'({len(header)})'
        )
    return out


def _alias_map_for(table_name: str) -> dict:
    table = str(table_name or '').strip().upper()
    if table in _AUSP_TABLES:
        return _COLUMN_ALIASES['AUSP']
    return _COLUMN_ALIASES.get(table, {})


def _rename_known_aliases(df: pd.DataFrame, table_name: str) -> pd.DataFrame:
    aliases = _alias_map_for(table_name)
    if df is None or not aliases:
        return df
    have = {_norm(col): col for col in df.columns}
    rename = {}
    taken = {_norm(col) for col in df.columns}
    for canonical, names in aliases.items():
        if _norm(canonical) in taken:
            continue
        for alias in names:
            hit = have.get(_norm(alias))
            if hit is None:
                continue
            rename[hit] = canonical
            taken.add(_norm(canonical))
            break
    if not rename:
        return df
    out = df.rename(columns=rename)
    print(f'   [HEADER] {table_name}: имена выгрузки приведены к техническим {rename}')
    return out


def _columns_look_unnamed(columns) -> bool:
    names = [str(col).strip() for col in columns]
    if not names:
        return False
    unnamed = 0
    for name in names:
        key = _norm(name)
        if not key or key.startswith('COL') or key.startswith('UNNAMED') or key.isdigit():
            unnamed += 1
    return unnamed >= max(1, int(len(names) * 0.6))


def apply_fixed_sap_header(df: pd.DataFrame, table_name: str) -> pd.DataFrame:
    """Привязывает фиксированную шапку, пока в кадре нет обязательных полей (MATNR, MTART и т.д.)."""
    if df is None:
        return df
    table = str(table_name or '').strip().upper()
    df = _rename_known_aliases(df, table_name)
    header, needed = fixed_header_for(table_name)
    if header is None or not needed:
        return df
    if table == 'MARA':
        if df.empty:
            return df
        if len(df.columns) == len(header):
            return _bind_header_by_position(df, table_name, header)
        promoted = _promote_embedded_header(df, table_name, header, ('MATNR', 'MTART', 'MAKTX'))
        if promoted is not None:
            if len(promoted.columns) == len(header):
                return _bind_header_by_position(promoted, table_name, header)
            return promoted
        sample = ', '.join(str(col) for col in list(df.columns)[:8])
        print(
            f'   [HEADER] {table_name}: шапка не привязана, столбцов {len(df.columns)} '
            f'(в коде {len(header)}), имена: {sample}'
        )
        return df
    if table in _AUSP_TABLES and not df.empty and len(df.columns) == len(header):
        return _bind_header_by_position(df, table_name, header)
    if df.empty or _names_present(df.columns, needed):
        return df
    promoted = _promote_embedded_header(df, table_name, header, needed)
    if promoted is not None:
        promoted = _rename_known_aliases(promoted, table_name)
        if _names_present(promoted.columns, needed):
            return promoted
        df = promoted
    if table == 'MARM' and len(df.columns) == len(header) - 1 and _columns_look_unnamed(df.columns):
        out = df.copy()
        out.columns = list(header[1:])
        print(
            f'   [HEADER] {table_name}: шапка без MANDT привязана по позиции '
            f'({len(out.columns)})'
        )
        return out
    if table == 'MARM' and _columns_look_unnamed(df.columns) and 3 <= len(df.columns) <= len(header):
        width = len(df.columns)
        names = list(header[:width]) if _norm(df.columns[0]) in {'', 'COL0', 'UNNAMED0', '0'} or width == len(header) else list(header[1:width + 1])
        if len(names) == width:
            out = df.copy()
            out.columns = names
            print(
                f'   [HEADER] {table_name}: безымянные столбцы привязаны по позиции '
                f'({width})'
            )
            return out
    if len(df.columns) == len(header):
        if _row_is_header(df.iloc[0].tolist(), header):
            out = df.iloc[1:].copy()
            out.columns = list(header)
            out.reset_index(drop=True, inplace=True)
            print(
                f'   [HEADER] {table_name}: первая строка была шапкой, '
                f'столбцы привязаны ({len(header)})'
            )
            return out
        out = df.copy()
        out.columns = list(header)
        print(
            f'   [HEADER] {table_name}: имена столбцов не распознаны, '
            f'привязана шапка по позиции ({len(header)})'
        )
        return out
    sample = ', '.join(str(col) for col in list(df.columns)[:8])
    print(
        f'   [HEADER] {table_name}: шапка не привязана, столбцов {len(df.columns)} '
        f'(в коде {len(header)}), имена: {sample}'
    )
    return df
